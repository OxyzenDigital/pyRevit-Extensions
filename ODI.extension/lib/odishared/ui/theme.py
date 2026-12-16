# -*- coding: utf-8 -*-
"""The look of every ODI tool window: odi_theme's brushes, the Kit* brushes of the shared styles (styles.xaml) and
the severity brushes, in Revit's light or dark theme. (WPF / IronPython.)

    theme.apply(win)              once, in the window's __init__, before the form is built
    theme.apply(win, dark=True)   force a theme (default: follow Revit)
    theme.brush(rgb_or_hex, a)    a frozen SolidColorBrush, for code that draws
    theme.sev_brush(x, dark)      the text brush of a check's severity (odishared.ui.severity)

Light values are Coffee Station's, so a window that adopts the kit looks the same in Revit's light theme."""

import os

import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
from System.IO import File
from System.Windows import SystemColors
from System.Windows.Markup import XamlReader
from System.Windows.Media import Color, SolidColorBrush

import odi_theme
from odishared.ui import severity as S

HERE = os.path.dirname(os.path.abspath(__file__))
STYLES = os.path.join(HERE, "styles.xaml")

KIT_LIGHT = {
    "KitChrome": "#F0F0F0",          # window background, status bar
    "KitPanel": "#FFFFFF",           # Properties palette, rows, lists
    "KitText": "#1E1E1E",
    "KitTextLight": "#6B6B6B",
    "KitLine": "#BEBEBE",
    "KitRowLine": "#E4E4E4",
    "KitCat": "#E3E3E3",             # category bar
    "KitCatLine": "#C9C9C9",
    "KitPalTitle": "#D6D6D6",
    "KitButton": "#F4F4F4",
    "KitField": "#FFFFFF",
    "KitFieldLine": "#ABABAB",
    "KitPrimary": "#0696D7",         # Autodesk blue: the one button that changes the model
    "KitPrimaryLine": "#0577AB",
    "KitCanvas": "#FFFFFF",          # preview background
}
KIT_DARK = {
    "KitChrome": "#2B2F36",
    "KitPanel": "#1F2329",
    "KitText": "#F2F2F2",
    "KitTextLight": "#A3A8B0",
    "KitLine": "#4B5059",
    "KitRowLine": "#353A42",
    "KitCat": "#3A3F47",
    "KitCatLine": "#4B5059",
    "KitPalTitle": "#353A42",
    "KitButton": "#3A3F47",
    "KitField": "#16191E",
    "KitFieldLine": "#5A606A",
    "KitPrimary": "#0696D7",
    "KitPrimaryLine": "#38B2EA",
    "KitCanvas": "#16191E",
}
SEV_KEYS = {S.FAIL: "KitFail", S.WARN: "KitWarn", S.OK: "KitOk", S.INFO: "KitInfo"}


def _color(c, a=255):
    if isinstance(c, (str, type(u""))):
        h = c.lstrip("#")
        if len(h) == 8:
            a, h = int(h[:2], 16), h[2:]
        c = (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    return Color.FromArgb(int(a), int(c[0]), int(c[1]), int(c[2]))


def brush(c, a=255):
    """A frozen brush of (r, g, b) or "#RRGGBB"; a: alpha 0-255."""
    b = SolidColorBrush(_color(c, a))
    b.Freeze()
    return b


def is_dark(win=None):
    """The theme the window was last given, else Revit's."""
    try:
        if win is not None and win.Resources.Contains("KitDark"):
            return bool(win.Resources["KitDark"])
    except Exception:
        pass
    return odi_theme.is_revit_dark_theme()


def sev_brush(x, dark=False):
    return brush(S.rgb(x, dark))


def _styles():
    return XamlReader.Parse(File.ReadAllText(STYLES))


def apply(win, dark=None):
    """Give the window the ODI look. dark None: follow Revit. Safe to call again on a theme change."""
    dark = odi_theme.is_revit_dark_theme() if dark is None else bool(dark)
    odi_theme.apply_window_theme(win, dark)
    res = win.Resources
    for k, v in (KIT_DARK if dark else KIT_LIGHT).items():
        res[k] = brush(v)
    for sev, k in SEV_KEYS.items():
        res[k] = sev_brush(sev, dark)
    res[SystemColors.ControlBrushKey] = res["KitChrome"]      # the corner between two scroll bars
    if not res.Contains("KitStyles"):                # kept in the resources: a plain Window takes no attributes
        res.MergedDictionaries.Add(_styles())
        res["KitStyles"] = True
    win.Background = res["KitChrome"]
    win.Foreground = res["KitText"]
    res["KitDark"] = dark
    return dark
