# -*- coding: utf-8 -*-
"""The settings column of every ODI window, made from a short list instead of XAML: grey category bars and
label | value rows as in Revit's Properties palette. A Form reads and writes the attributes of plain objects (a tool's
Config, its model options). The window needs the styles Cat, Row, RowLabel and Hint: odishared.ui.theme.apply(win)
adds them. (WPF / IronPython; first written as commkitchen.form.)

    f = Form(win, win.pnlForm, changed)
    f.cat("counter", u"Counter")
    f.length(lambda: cfg, "counter_h", u"Height", tip=u"ADA 902.3: 34 in max")
    f.anchor(lambda: cfg, "floor_sink_at", u"Floor sink", along=u"From the end", back=u"From the back wall")
    f.load()          # attributes -> controls; changed() runs on every edit: then f.store() and re-plan
"""

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")

from System.Windows import GridLength, GridUnitType, TextWrapping, Thickness
from System.Windows.Controls import Border, CheckBox, ColumnDefinition, ComboBox, Expander, Grid, StackPanel, TextBlock, TextBox

from odishared.ui import fmt as C


class Opt(object):
    """A combo entry (the combos show .Label)."""

    def __init__(self, key, label):
        self.Key, self.Label = key, label

    def ToString(self):
        return self.Label


def fill(cb, pairs, sel=None):
    cb.Items.Clear()
    for k, label in pairs:
        cb.Items.Add(Opt(k, label))
    pick(cb, sel)


def pick(cb, key):
    for i in range(cb.Items.Count):
        if cb.Items[i].Key == key:
            cb.SelectedIndex = i
            return True
    cb.SelectedIndex = 0 if cb.Items.Count else -1
    return False


def number(text, default=None):
    try:
        return float((text or u"").replace(u",", u"").strip())
    except Exception:
        return default


class Form(object):
    def __init__(self, win, panel, changed):
        self.win, self.panel, self._changed = win, panel, changed
        self.filling = False
        self.fields = []                 # (load(), store())
        self.body = None
        self.ctl = {}
        self.infos = {}
        self.cats = {}

    # -- rows -------------------------------------------------------------------------------------
    def cat(self, key, title, open_=True):
        ex = Expander()
        ex.Style = self.win.FindResource("Cat")
        ex.Header = title
        ex.IsExpanded = open_
        self.body = StackPanel()
        ex.Content = self.body
        self.panel.Children.Add(ex)
        self.cats[key] = ex
        return self.body

    def _border(self, child):
        b = Border()
        b.Style = self.win.FindResource("Row")
        b.Child = child
        self.body.Children.Add(b)
        return b

    def row(self, label, control, tip=None, width=170.0, extra=None):
        g = Grid()
        for w in (None, width) + ((58.0,) if extra is not None else ()):
            cd = ColumnDefinition()
            cd.Width = GridLength(1, GridUnitType.Star) if w is None else GridLength(w)
            g.ColumnDefinitions.Add(cd)
        tb = TextBlock()
        tb.Style = self.win.FindResource("RowLabel")
        tb.Text = label
        g.Children.Add(tb)
        n = 1
        if extra is not None:
            Grid.SetColumn(extra, 1)
            g.ColumnDefinitions[1].Width = GridLength(44.0)
            g.ColumnDefinitions[2].Width = GridLength(112.0)
            extra.Margin = Thickness(0, 0, 4, 0)
            g.Children.Add(extra)
            n = 2
        Grid.SetColumn(control, n)
        g.Children.Add(control)
        if tip:
            g.ToolTip = tip
        self._border(g)
        return control

    def info(self, key, text=u""):
        """A grey line of text that the result fills in."""
        tb = TextBlock()
        tb.Style = self.win.FindResource("Hint")
        tb.Text = text
        self._border(tb)
        self.infos[key] = tb
        return tb

    def say(self, key, text):
        tb = self.infos.get(key)
        if tb is not None:
            tb.Text = text

    # -- controls -----------------------------------------------------------------------------------
    def _ch(self, s, e):
        if not self.filling:
            self._changed()

    def _key(self, s, e):
        if str(e.Key) in ("Return", "Enter"):
            self._ch(s, e)

    def _combo(self, pairs):
        cb = ComboBox()
        fill(cb, pairs)
        cb.SelectionChanged += self._ch
        return cb

    def _box(self):
        b = TextBox()
        b.Tag = u""

        def lost(s, e):
            if b.Text != b.Tag:
                b.Tag = b.Text
                self._ch(s, e)
        b.LostFocus += lost
        b.KeyUp += self._key
        return b

    def combo(self, obj, attr, label, pairs, tip=None, get=None, put=None):
        """get(value) / put(key): what the attribute holds <-> the entry's key."""
        cb = self.row(label, self._combo(pairs), tip)
        self.ctl[attr] = cb

        def load():
            v = getattr(obj(), attr)
            pick(cb, get(v) if get else v)

        def store():
            o = cb.SelectedItem
            if o is not None:
                setattr(obj(), attr, put(o.Key) if put else o.Key)
        self.fields.append((load, store))
        return cb

    def check(self, obj, attr, label, tip=None):
        c = CheckBox()
        tb = TextBlock()
        tb.Text = label
        tb.TextWrapping = TextWrapping.Wrap
        c.Content = tb
        if tip:
            c.ToolTip = tip
        c.Checked += self._ch
        c.Unchecked += self._ch
        self._border(c)
        self.ctl[attr] = c

        def load():
            c.IsChecked = bool(getattr(obj(), attr))

        def store():
            setattr(obj(), attr, bool(c.IsChecked))
        self.fields.append((load, store))
        return c

    def compass(self, obj, attr):
        """The waste-water compass (odishared.compass): the attribute holds the direction in the model (flow.py),
        the compass shows it as the active Revit view does."""
        from odishared import compass as CP
        from odishared import flow as FL
        host = StackPanel()
        self._border(host)

        def changed(_b):
            if not self.filling:
                self._changed()
        cp = CP.Compass(host, changed)
        self.ctl[attr] = cp

        def load():
            v = getattr(obj(), attr)
            cp.set(None if v is None else FL.to_view(v, *FL.VIEW))

        def store():
            setattr(obj(), attr, None if cp.value is None else FL.to_world(cp.value, *FL.VIEW))
        self.fields.append((load, store))
        return cp

    def length(self, obj, attr, label, tip=None, blank=False, default=None):
        b = self.row(label, self._box(), tip)
        self.ctl[attr] = b

        def load():
            v = getattr(obj(), attr)
            b.Text = C.ft_in(v) if v else u""
            b.Tag = b.Text

        def store():
            v = C.parse(b.Text) if b.Text.strip() else None
            if v is None and not blank:
                v = default if default is not None else getattr(obj(), attr)
            setattr(obj(), attr, v)
        self.fields.append((load, store))
        return b

    def num(self, obj, attr, label, tip=None, k=1.0, lo=None, hi=None, blank=False, whole=False):
        """k: what is shown x k = what is kept."""
        b = self.row(label, self._box(), tip)
        self.ctl[attr] = b

        def load():
            v = getattr(obj(), attr)
            b.Text = u"{0:.10g}".format(round(v / k, 3)) if v is not None and (v or not blank) else u""
            b.Tag = b.Text

        def store():
            v = number(b.Text)
            if v is None:
                if blank:
                    setattr(obj(), attr, None)
                return
            v = v * k
            if lo is not None:
                v = max(v, lo)
            if hi is not None:
                v = min(v, hi)
            setattr(obj(), attr, int(round(v)) if whole else v)
        self.fields.append((load, store))
        return b

    def count(self, key, label, get, put, walls=None, tip=None):
        """A quantity, and the wall it goes on. get() -> (n, wall); put(n, wall)."""
        b = self._box()
        if walls is None:
            self.row(label, b, tip, width=44.0)
            cb = None
        else:
            cb = self._combo(walls)
            self.row(label, cb, tip, extra=b)
        self.ctl[key] = b

        def load():
            n, w = get()
            b.Text = u"{0}".format(int(n))
            b.Tag = b.Text
            if cb is not None:
                pick(cb, w)

        def store():
            n = int(max(number(b.Text, 0), 0))
            o = cb.SelectedItem if cb is not None else None
            put(min(n, 12), o.Key if o is not None else "auto")
        self.fields.append((load, store))

    def anchor(self, obj, attr, label, along=u"Offset along", back=u"From the back wall", ends=None, tip=None):
        """Where one item goes: placed by the tool ("auto"), or from one end of the run plus from the back wall.
        back=None leaves out the back-wall row; "back" then stays None.
        The attribute holds {"from": "auto" | "start" | "end", "along": inches, "back": inches}; along is to the
        item's centre, back to its centre from the face of the wall behind. ends: [(key, label)] to name the
        run's ends as the tool calls them (default Start / End)."""
        pairs = [("auto", u"Where the tool puts it")] + list(ends or [("start", u"From the start"),
                                                                       ("end", u"From the end")])
        cb = self.row(label, self._combo(pairs), tip)
        a = self.row(u"   " + along, self._box(), tip)
        b = self.row(u"   " + back, self._box(), tip) if back is not None else None
        boxes = [(a, "along")] + ([(b, "back")] if b is not None else [])
        self.ctl[attr] = cb

        def cur():
            v = getattr(obj(), attr, None) or {}
            return {"from": v.get("from", "auto"), "along": v.get("along"), "back": v.get("back")}

        def load():
            v = cur()
            pick(cb, v["from"])
            for box, k in boxes:
                box.Text = C.ft_in(v[k]) if v[k] is not None else u""
                box.Tag = box.Text
                box.IsEnabled = v["from"] != "auto"

        def store():
            v = cur()
            o = cb.SelectedItem
            v["from"] = o.Key if o is not None else "auto"
            for box, k in boxes:
                t = box.Text.strip()
                v[k] = C.parse(t) if t else None
                box.IsEnabled = v["from"] != "auto"
            setattr(obj(), attr, v)
        self.fields.append((load, store))
        return cb

    # -------------------------------------------------------------------------------------------------
    def load(self):
        was, self.filling = self.filling, True
        try:
            for ld, _st in self.fields:
                ld()
        finally:
            self.filling = was

    def store(self):
        for _ld, st in self.fields:
            st()
