# -*- coding: utf-8 -*-
"""
Shared WPF / Revit theme palette and listener helpers for ODI.extension.

IronPython 2.7 + CPython 3 compatible (with graceful guards for non-Revit tests).
"""

try:
    _STR_TYPES = (basestring,)
except NameError:
    _STR_TYPES = (str,)

try:
    import clr
    clr.AddReference("System")
    clr.AddReference("PresentationCore")
    clr.AddReference("PresentationFramework")
    clr.AddReference("WindowsBase")
    from System.Windows import SystemColors
    from System.Windows.Media import BrushConverter
    _HAS_WPF = True
except Exception:
    clr = None
    SystemColors = None
    BrushConverter = None
    _HAS_WPF = False

try:
    from Autodesk.Revit.UI import UIThemeManager, UITheme
    _HAS_THEME = True
except Exception:
    UIThemeManager = None
    UITheme = None
    _HAS_THEME = False


DARK_PALETTE = {
    "WindowBrush": "#1F2937",
    "ToolbarBrush": "#1F2937",
    "ControlBrush": "#111827",
    "FooterBrush": "#111827",
    "AltRowBrush": "#1F2937",
    "TextBrush": "#F9FAFB",
    "TextLightBrush": "#9CA3AF",
    "BorderBrush": "#4B5563",
    "ButtonBrush": "#374151",
    "HoverBrush": "#374151",
    "AccentBrush": "#3B82F6",
    "OnAccentTextBrush": "#FFFFFF",
    "SelectionBrush": "#1E3A8A",
    "SelectionBorderBrush": "#3B82F6",
    "SelectionTextBrush": "White",
    "InactiveSelectionBrush": "#374151",
    "CardBrush": "#374151",
    "CardBorderBrush": "#4B5563",
    "CardTextBrush": "#FFFFFF",
    "CardSubTextBrush": "#D1D5DB",
    "CardLabelBrush": "#9CA3AF",
    "CardValueBrush": "#FFFFFF",
    "CardAccentBrush": "#60A5FA",
    "SuccessBrush": "#064E3B",
    "SuccessTextBrush": "#6EE7B7",
    "UpdateBrush": "#78350F",
    "UpdateTextBrush": "#FDE047",
    "ErrorBrush": "#7F1D1D",
    "ErrorTextBrush": "#FECACA",
}

LIGHT_PALETTE = {
    "WindowBrush": "#F3F3F3",
    "ToolbarBrush": "#EBF4FA",
    "ControlBrush": "#FFFFFF",
    "FooterBrush": "#EFEFEF",
    "AltRowBrush": "#FAFAFA",
    "TextBrush": "#333333",
    "TextLightBrush": "#888888",
    "BorderBrush": "#CCCCCC",
    "ButtonBrush": "#DDDDDD",
    "HoverBrush": "#E5E5E5",
    "AccentBrush": "#0078D7",
    "OnAccentTextBrush": "#FFFFFF",
    "SelectionBrush": "#CCE8FF",
    "SelectionBorderBrush": "#0078D7",
    "SelectionTextBrush": "Black",
    "InactiveSelectionBrush": "#E0E0E0",
    "CardBrush": "#FFFFFF",
    "CardBorderBrush": "#DCDCDC",
    "CardTextBrush": "#000000",
    "CardSubTextBrush": "#666666",
    "CardLabelBrush": "#888888",
    "CardValueBrush": "#000000",
    "CardAccentBrush": "#0078D7",
    "SuccessBrush": "#DCFCE7",
    "SuccessTextBrush": "#166534",
    "UpdateBrush": "#FEF3C7",
    "UpdateTextBrush": "#92400E",
    "ErrorBrush": "#FEE2E2",
    "ErrorTextBrush": "#991B1B",
}


def _to_str(val):
    if val is None:
        return u""
    if isinstance(val, _STR_TYPES):
        return val
    try:
        return unicode(val)
    except NameError:
        return str(val)


def is_revit_dark_theme():
    """Check if Revit is currently using Dark Theme; returns False outside Revit."""
    if _HAS_THEME and UIThemeManager is not None and UITheme is not None:
        try:
            return bool(UIThemeManager.CurrentTheme == UITheme.Dark)
        except Exception:
            pass
    return False


def resolve_is_dark(theme_mode):
    """Resolve 'Auto' / 'Light' / 'Dark' theme mode into a boolean."""
    mode = _to_str(theme_mode)
    if mode == u"Dark":
        return True
    if mode == u"Light":
        return False
    return bool(is_revit_dark_theme())


def apply_window_theme(window, is_dark):
    """Apply semantic brush palette and SystemColors selection keys to window.Resources."""
    resolved = bool(is_dark)
    resources = getattr(window, "Resources", None) if window is not None else None
    if resources is None or BrushConverter is None:
        return resolved

    colors = DARK_PALETTE if resolved else LIGHT_PALETTE
    bc = BrushConverter()
    for key, hex_val in colors.items():
        resources[key] = bc.ConvertFromString(hex_val)

    if SystemColors is not None:
        resources[SystemColors.HighlightBrushKey] = bc.ConvertFromString(colors["SelectionBrush"])
        resources[SystemColors.HighlightTextBrushKey] = bc.ConvertFromString(colors["SelectionTextBrush"])
        resources[SystemColors.InactiveSelectionHighlightBrushKey] = bc.ConvertFromString(
            colors["InactiveSelectionBrush"]
        )
        resources[SystemColors.InactiveSelectionHighlightTextBrushKey] = bc.ConvertFromString(
            colors["TextBrush"]
        )

    return resolved


def attach_revit_theme_listener(host_app, dispatch_fn, on_changed_fn):
    """Attach Revit 2024+ ThemeChanged listener; returns handler reference or None."""
    try:
        if host_app is None or not hasattr(host_app, "is_newer_than"):
            return None
        if not host_app.is_newer_than(2024, True):
            return None
        uiapp = getattr(host_app, "uiapp", None)
        if uiapp is None or not hasattr(uiapp, "ThemeChanged"):
            return None
        if dispatch_fn is None or on_changed_fn is None:
            return None

        def _handler(_sender, _args):
            dispatch_fn(on_changed_fn)

        uiapp.ThemeChanged += _handler
        return _handler
    except Exception:
        return None


def detach_revit_theme_listener(host_app, events_mod, handler):
    """Safely detach a Revit ThemeChanged handler directly or via Revit context."""
    if handler is None or host_app is None:
        return
    try:
        if (
            not getattr(host_app, "has_api_context", False)
            and events_mod is not None
            and hasattr(events_mod, "execute_in_revit_context")
        ):
            def _detach():
                try:
                    uiapp = getattr(host_app, "uiapp", None)
                    if uiapp is not None and hasattr(uiapp, "ThemeChanged"):
                        uiapp.ThemeChanged -= handler
                except Exception:
                    pass

            events_mod.execute_in_revit_context(_detach)
        else:
            uiapp = getattr(host_app, "uiapp", None)
            if uiapp is not None and hasattr(uiapp, "ThemeChanged"):
                uiapp.ThemeChanged -= handler
    except Exception:
        pass
