# -*- coding: utf-8 -*-
"""Stand-ins for the Revit API (Autodesk.*) and pyrevit, so a tool's window can open outside Revit. (IronPython 2.7.)

The model they show is empty: a collector finds nothing, nothing is selected, GetElement returns None. Any other name
asked of them exists and does nothing. They are for opening and working a window, not for testing what it does to a
model: a result that comes from a stand-in means nothing.

    standins.install(dark=False)      before the tool is imported
    standins.errors                   what failed in events.execute_in_revit_context"""

import sys
import traceback
import types

import clr

errors = []
NONE = ("GetElement", "FirstElement", "FirstElementId", "LookupParameter", "get_Parameter", "GetEntity", "Lookup",
        "get_BoundingBox", "GenLevel", "GetRoomAtPoint")
TRUE = ("IsValidObject",)


def _value(name):
    """What a stand-in answers for `name`."""
    if name in NONE:
        return None if name == "GenLevel" else (lambda *a, **k: None)
    if name in TRUE:
        return True
    if name[:2] == "Is" and name[2:3].isupper():
        return False
    if name in ("PathName", "Title", "Name", "UniqueId"):
        return u""
    return StandIn()


class Meta(type):
    """A stand-in class: any static member of it is there, always the same one (so enum values compare)."""

    def __getattr__(cls, name):
        if name.startswith("__"):
            raise AttributeError(name)
        c = Meta(str(name), (StandIn,), {})
        c._number = Meta._next = Meta._next - 1          # an enum value: a number of its own, negative as Revit's are
        setattr(cls, name, c)
        return c

    _next = -2000000

    def __int__(cls):
        return cls.__dict__.get("_number", -1)


class StandIn(object):
    __metaclass__ = Meta

    def __init__(self, *a, **k):
        pass

    def __getattr__(self, name):
        if name.startswith("__"):
            raise AttributeError(name)
        return _value(name)

    def __call__(self, *a, **k):
        return StandIn()

    def __iter__(self):
        return iter(())

    def __len__(self):
        return 0

    def __nonzero__(self):
        return True

    def __getitem__(self, k):
        raise KeyError(k)

    def __enter__(self):
        return self

    def __exit__(self, *a):
        return False


class XYZ(object):
    """Real arithmetic: plans are turned and placed with it."""

    def __init__(self, x=0.0, y=0.0, z=0.0):
        self.X, self.Y, self.Z = float(x), float(y), float(z)

    def __add__(self, o):
        return XYZ(self.X + o.X, self.Y + o.Y, self.Z + o.Z)

    def __sub__(self, o):
        return XYZ(self.X - o.X, self.Y - o.Y, self.Z - o.Z)

    def __mul__(self, k):
        return XYZ(self.X * k, self.Y * k, self.Z * k)

    __rmul__ = __mul__

    def __div__(self, k):
        return self * (1.0 / k)

    __truediv__ = __div__

    def __neg__(self):
        return self * -1.0

    def DotProduct(self, o):
        return self.X * o.X + self.Y * o.Y + self.Z * o.Z

    def CrossProduct(self, o):
        return XYZ(self.Y * o.Z - self.Z * o.Y, self.Z * o.X - self.X * o.Z, self.X * o.Y - self.Y * o.X)

    def GetLength(self):
        return self.DotProduct(self) ** 0.5

    def DistanceTo(self, o):
        return (self - o).GetLength()

    def Normalize(self):
        n = self.GetLength()
        return self * (1.0 / n) if n else self


XYZ.BasisX, XYZ.BasisY, XYZ.BasisZ, XYZ.Zero = XYZ(1), XYZ(0, 1), XYZ(0, 0, 1), XYZ()


class ElementId(object):
    def __init__(self, v=-1):
        try:
            self.Value = self.IntegerValue = int(v)
        except Exception:
            self.Value = self.IntegerValue = -1

    def __eq__(self, o):
        return isinstance(o, ElementId) and o.Value == self.Value

    def __ne__(self, o):
        return not self == o

    def __hash__(self):
        return hash(self.Value)


ElementId.InvalidElementId = ElementId(-1)


class UnitFormatUtils(object):
    """Revit's own length formatter is not here: it raises, and a tool uses its own."""

    @staticmethod
    def Format(*a):
        raise NotImplementedError("UnitFormatUtils, outside Revit")

    TryParse = Format


REAL = {"XYZ": XYZ, "ElementId": ElementId, "UnitFormatUtils": UnitFormatUtils}


class Module(types.ModuleType):
    def __getattr__(self, name):
        if name.startswith("__"):
            raise AttributeError(name)
        if name in REAL:
            v = REAL[name]
        elif name.endswith("Exception"):
            v = type(str(name), (Exception,), {})
        else:
            v = Meta(str(name), (StandIn,), {})
        setattr(self, name, v)
        return v


class Finder(object):
    """Every Autodesk.* and pyrevit.* module exists."""

    def find_module(self, name, path=None):
        return self if name.split(".")[0] in ("Autodesk", "pyrevit", "pyrevitlib", "rpw") else None

    def load_module(self, name):
        m = sys.modules.get(name)
        if m is None:
            m = Module(name)
            m.__path__ = []
            m.__loader__ = self
            sys.modules[name] = m
        return m


def _forms():
    import os
    clr.AddReference("pyRevitLabs.IronPython.Wpf")
    import wpf
    from System.Windows import Window
    m = Module("pyrevit.forms")

    class WPFWindow(Window):
        def __init__(self, xaml_source, handle_esc=True, set_owner=True, **k):
            wpf.LoadComponent(self, os.path.abspath(xaml_source))

        def show(self, modal=False):
            self.Show()

        def show_dialog(self):
            self.Show()

        def hide(self):
            self.Hide()

    m.WPFWindow = WPFWindow
    m.alert = lambda *a, **k: errors.append(u"a dialog asked: {0}".format(a[0] if a else u"")) or False
    for n in ("pick_file", "save_file", "pick_folder", "ask_for_string", "CommandSwitchWindow"):
        setattr(m, n, lambda *a, **k: None)
    m.activate_open_window = lambda *a: False
    m.toast = lambda *a, **k: None
    return m


class _Config(object):
    """No stored settings: every tool starts from its defaults, and nothing is saved."""

    def get_option(self, name, default=None):
        return default

    def has_option(self, name):
        return False

    def set_option(self, name, value):
        pass

    def __getattr__(self, name):
        raise AttributeError(name)


def _script():
    m, env = Module("pyrevit.script"), {}
    m.get_config = lambda *a, **k: _Config()
    m.save_config = lambda *a: None
    m.set_envvar = env.__setitem__
    m.get_envvar = env.get
    return m


def _events():
    m = Module("pyrevit.revit.events")

    def in_context(fn, *a, **k):
        try:
            return fn(*a, **k)
        except Exception:
            errors.append(traceback.format_exc())
    m.execute_in_revit_context = in_context
    m.handle = lambda *names: (lambda fn: fn)
    m.stop_events = m.start_events = lambda *a: None
    m.delayed_unregister_exec_handlers = lambda *a: None
    return m


class _Host(object):
    def __init__(self):
        self.doc, self.uidoc, self.app, self.uiapp = StandIn(), StandIn(), StandIn(), StandIn()
        self.active_view = None
        self.version, self.build = 2027, u"outside Revit"

    def is_older_than(self, v):
        return self.version < int(v)

    def is_newer_than(self, v, or_equal=False):
        return self.version > int(v) or (or_equal and self.version == int(v))


def install(dark=False):
    sys.meta_path.insert(0, Finder())
    real = clr.AddReference

    def add_reference(*names):
        for n in names:
            if not str(n).startswith(("RevitAPI", "AdWindows", "UIFramework")):
                real(n)
    clr.AddReference = add_reference

    import Autodesk.Revit.UI as UI
    UI.UIThemeManager.CurrentTheme = UI.UITheme.Dark if dark else UI.UITheme.Light

    import pyrevit
    import pyrevit.revit
    pyrevit.HOST_APP = _Host()
    pyrevit.EXEC_PARAMS = None
    import Autodesk.Revit.DB as DB
    pyrevit.DB, pyrevit.UI = DB, UI
    for name, mod in (("forms", _forms()), ("script", _script())):
        setattr(pyrevit, name, mod)
        sys.modules["pyrevit." + name] = mod
    ev = _events()
    pyrevit.revit.events = ev
    sys.modules["pyrevit.revit.events"] = ev
