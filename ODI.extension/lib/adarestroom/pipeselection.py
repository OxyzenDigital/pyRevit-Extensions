# -*- coding: utf-8 -*-
"""Choose the project types used by the restroom plumbing networks."""

import os

from pyrevit import forms
from odishared.ui import theme as UT


class SelectionWindow(forms.WPFWindow):
    KEYS = ("cbCwPipeType", "cbHwPipeType", "cbDwvPipeType", "cbDwvWye")

    def __init__(self, owner, controls):
        forms.WPFWindow.__init__(self, os.path.join(os.path.dirname(__file__), "pipeselection.xaml"))
        UT.apply(self)
        self.Owner = owner
        self.controls = controls
        for key in self.KEYS:
            target = getattr(self, key)
            target.ItemsSource = controls[key].ItemsSource
            target.SelectedIndex = controls[key].SelectedIndex
        self.btnApply.Click += self._apply

    def _apply(self, sender, args):
        for key in self.KEYS:
            self.controls[key].SelectedIndex = getattr(self, key).SelectedIndex
        self.DialogResult = True
