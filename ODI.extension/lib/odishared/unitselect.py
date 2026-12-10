# -*- coding: utf-8 -*-
"""Select Unit: choose placed units and which of their parts, then select them, add them to the selection or save them
as one of Revit's selection sets. (Revit / IronPython.)"""

import os

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
from System.Windows import HorizontalAlignment, TextTrimming
from System.Windows.Controls import CheckBox, Dock, DockPanel, TextBlock

from Autodesk.Revit.Exceptions import OperationCanceledException
from Autodesk.Revit.UI.Selection import ISelectionFilter, ObjectType
from pyrevit import forms, revit, script

import odi_theme
from odishared import units as U

TITLE = u"Select Unit"
ALL = [k for k, _n, _t in U.PARTS]


class _InUnit(ISelectionFilter):
    """Only elements of the listed units: a set lookup on hover, not a read of the element's parameters."""
    def __init__(self, units):
        self.want = set(U._val(i) for u in units for i in u.ids())

    def AllowElement(self, e):
        try:
            return U._val(e.Id) in self.want
        except Exception:
            return False

    def AllowReference(self, ref, pt):
        return False


class Window(forms.WPFWindow):
    def apply_contrast_foregrounds(self):
        """Off: pyRevit would fix black text on our brushes before the dark theme is applied."""

    def __init__(self, units, ticked, parts, sets):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "unitselect.xaml"))
        odi_theme.apply_window_theme(self, odi_theme.is_revit_dark_theme())
        self.units, self.answer = units, None
        self._busy, self._named = True, False
        self.unit_boxes = [self._row(self.pnlUnits, u.name, str(len(u.ids())), None, k in ticked)[0]
                           for k, u in enumerate(units)]
        rows = [self._row(self.pnlParts, n, u"", tip, k in parts) for k, n, tip in U.PARTS]
        self.part_boxes, self.part_counts = [r[0] for r in rows], [r[1] for r in rows]
        for s in sorted(sets):
            self.cbSet.Items.Add(s)
        self._busy = False
        self.chkAll.Click += self._all
        self.btnPick.Click += lambda s, e: self._done("pick")
        self.btnSelect.Click += lambda s, e: self._done("select")
        self.btnAdd.Click += lambda s, e: self._done("add")
        self.btnSave.Click += self._save
        self.cbSet.SelectionChanged += self._set_chosen
        self.cbSet.PreviewKeyDown += self._set_chosen
        self._show()

    def _row(self, panel, text, count, tip, on):
        row = DockPanel()
        n = TextBlock()
        n.Text = count
        n.HorizontalAlignment = HorizontalAlignment.Right
        n.SetResourceReference(TextBlock.ForegroundProperty, "TextLightBrush")
        n.Margin = self.btnSelect.Margin
        DockPanel.SetDock(n, Dock.Right)
        row.Children.Add(n)
        t = TextBlock()                                  # a TextBlock: an underscore in a name is not an access key
        t.Text = text
        t.TextTrimming = TextTrimming.CharacterEllipsis
        c = CheckBox()
        c.Content = t
        c.IsChecked = on
        c.ToolTip = tip
        c.Checked += self._show
        c.Unchecked += self._show
        row.Children.Add(c)
        panel.Children.Add(row)
        return c, n

    # -- what is ticked --------------------------------------------------------------------------
    def ticked(self):
        return [k for k, c in enumerate(self.unit_boxes) if c.IsChecked]

    def parts(self):
        return [k for k, c in zip(ALL, self.part_boxes) if c.IsChecked]

    def ids(self):
        parts = self.parts()
        return [i for k in self.ticked() for i in self.units[k].ids(parts)]

    def _count(self, mine, parts):
        return sum(len(u.parts[k]) for u in mine for k in parts)

    def _show(self, *_args):
        if self._busy:
            return
        mine = [self.units[k] for k in self.ticked()]
        for k, n in zip(ALL, self.part_counts):
            n.Text = str(self._count(mine, [k])) if mine else u""
        parts = self.parts()
        self.chkAll.IsChecked = len(parts) == len(ALL)
        n = self._count(mine, parts)                     # counted, not listed: this runs on every tick
        self.txtCount.Text = (u"{0} elements".format(n) if n else u"Tick a unit, or pick one in the model" if not mine
                              else u"Tick a part" if not parts else u"None of these in the unit")
        for b in (self.btnSelect, self.btnAdd, self.btnSave):
            b.IsEnabled = n > 0
        if not self._named:                              # until a name is typed or chosen, suggest one
            self._busy = True
            self.cbSet.Text = U.label(mine, parts) if n else u""
            self._busy = False

    def _all(self, sender, args):
        on = bool(self.chkAll.IsChecked)
        self._busy = True
        for c in self.part_boxes:
            c.IsChecked = on
        self._busy = False
        self._show()

    # -- leaving ---------------------------------------------------------------------------------
    def _set_chosen(self, sender, args):
        self._named = self._named or not self._busy

    def _save(self, sender, args):
        self.set_name = U.clean(self.cbSet.Text)
        if not self.set_name:
            self.cbSet.Focus()
            return
        self._done("save")

    def _done(self, answer):
        self.answer = answer
        self.Close()


def _save_set(doc, name, ids):
    """True when the set was saved."""
    add = False
    if name in U.sets(doc):
        how = forms.alert(u"The selection set '{0}' exists.".format(name), title=TITLE, warn_icon=False,
                          options=[u"Add to it", u"Replace it", u"Cancel"])
        if how not in (u"Add to it", u"Replace it"):
            return False
        add = how == u"Add to it"
    try:
        with revit.Transaction(u"Save selection set"):
            n = U.save_set(doc, name, ids, add)
    except Exception as ex:
        forms.alert(u"The selection set was not saved.\n{0}".format(ex), title=TITLE)
        return False
    forms.alert(u"'{0}' holds {1} elements. Load it from Manage > Selection.".format(name, n), title=TITLE,
                warn_icon=False)
    return True


def _pick(uidoc, units):
    """Index of the unit of an element the user clicks, or None."""
    with forms.WarningBar(title=u"Pick any element of a unit (Esc: back)"):
        try:
            ref = uidoc.Selection.PickObject(ObjectType.Element, _InUnit(units), u"Pick any element of a unit")
        except OperationCanceledException:
            return None
    for u in U.containing(units, [ref.ElementId]):
        return units.index(u)
    return None


def run():
    uidoc, doc = revit.uidoc, revit.doc
    units = U.read(doc)
    if not units:
        forms.alert(u"There are no ODI units in this model. A restroom, walk-in cooler or kitchen is marked as a unit "
                    u"when its tool places or updates it.", title=TITLE, warn_icon=False)
        return
    cfg = script.get_config("ODI_SelectUnit")
    parts = [k for k in (cfg.get_option("parts", ALL) or ALL) if k in ALL]
    # what is selected now: picking in the model clears it, and Add to selection is to keep it
    chosen = list(uidoc.Selection.GetElementIds())
    ticked = set(units.index(u) for u in U.containing(units, chosen)) if chosen else set()
    if len(units) == 1:
        ticked = set([0])
    while True:
        w = Window(units, ticked, parts, U.sets(doc))
        w.ShowDialog()
        ticked, parts = set(w.ticked()), w.parts()
        if w.answer == "pick":
            k = _pick(uidoc, units)
            if k is not None:
                ticked.add(k)
            continue
        if w.answer is None:
            return
        cfg.parts = parts
        script.save_config()
        if w.answer == "save":
            if _save_set(doc, w.set_name, w.ids()):
                return
            continue
        U.select(uidoc, (chosen if w.answer == "add" else []) + w.ids())
        return
