# -*- coding: utf-8 -*-
"""Choose the project types used by the restroom plumbing networks."""

import os

from System.Windows import Visibility
from pyrevit import forms
from odishared.ui import theme as UT


class SelectionWindow(forms.WPFWindow):
    KEYS = ("cbCwPipeType", "cbHwPipeType", "cbDwvPipeType")

    def __init__(self, owner, controls, rebuild_mode=False):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "pipeselection.xaml"))
        UT.apply(self)
        self.Owner = owner
        self.controls = controls
        for key in self.KEYS:
            target = getattr(self, key)
            target.ItemsSource = controls[key].ItemsSource
            target.SelectedIndex = controls[key].SelectedIndex
        if "cbDuctType" in controls and hasattr(self, "cbDuctType"):
            self.cbDuctType.ItemsSource = controls["cbDuctType"].ItemsSource
            self.cbDuctType.SelectedIndex = controls["cbDuctType"].SelectedIndex
            pnl_duct = getattr(self, "pnlDuctType", None)
            if pnl_duct is not None:
                pnl_duct.Visibility = Visibility.Visible
        self.rebuild_scope = {"dwv": True, "water": True, "hvac": True, "elec": False}
        if rebuild_mode:
            pnl_scope = getattr(self, "pnlRebuildScope", None)
            if pnl_scope is not None:
                pnl_scope.Visibility = Visibility.Visible
            self.Title = u"Rebuild Systems & Pipe Types"
            if getattr(self, "txtHeadline", None) is not None:
                self.txtHeadline.Text = u"Rebuild systems & pipe types"
            self.btnApply.Content = u"Rebuild selected systems"
        self.btnApply.Click += self._apply

    def _apply(self, sender, args):
        for key in self.KEYS:
            self.controls[key].SelectedIndex = getattr(self, key).SelectedIndex
        duct_cb = getattr(self, "cbDuctType", None)
        if duct_cb is not None and "cbDuctType" in self.controls:
            self.controls["cbDuctType"].SelectedIndex = duct_cb.SelectedIndex
        scope = getattr(self, "rebuild_scope", None)
        if isinstance(scope, dict):
            for name, attr in (("dwv", "chkRebuildDwv"), ("water", "chkRebuildWater"),
                               ("hvac", "chkRebuildHvac"), ("elec", "chkRebuildElec")):
                chk = getattr(self, attr, None)
                if chk is not None:
                    scope[name] = bool(chk.IsChecked)
        self.DialogResult = True
