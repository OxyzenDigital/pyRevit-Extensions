# -*- coding: utf-8 -*-
"""The ODI UI kit: what makes every tool window look, read and work the same (docs/UI_STANDARD.md).

    theme      the look: odi_theme brushes + the shared styles (styles.xaml), light or dark as Revit
    form       the settings column: category bars and label | value rows, built from a short list
    severity   one meaning for a check's result: word, mark, order, colour; the headline   (pure Python)
    checks     the Checks list
    review     markers at the items on the preview; select and zoom in Revit
    window     one modeless window per tool, work sent to Revit, busy state
    working    the moving bar, what the tool does and the seconds so far; first use since Revit started
    fmt        lengths as 7'-6 1/2"                                                          (pure Python)
"""
