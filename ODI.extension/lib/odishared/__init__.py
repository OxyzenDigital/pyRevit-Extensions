# -*- coding: utf-8 -*-
"""Shared ODI pieces any extension tool can reuse (Revit 2022+, IronPython 2.7 / CPython).

    params     - the ODI shared parameters (fixed GUIDs) and the 'ODI Item Key' / 'ODI Item Source' project
                 parameters that tell a tool what an element is and which tool placed it
    clearance  - 'ODI - Clearance Zone': the one family for clearances; place, refresh, show / hide, tag, schedule
    mepkit     - pipe and duct helpers: pick or copy a type, connectors, elbows and tees, commit without dialogs
    follow     - keeps an element beside the one it belongs to (offset maths, pose, move)

See README.md in this folder.
"""
