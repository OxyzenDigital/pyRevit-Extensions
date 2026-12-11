# -*- coding: utf-8 -*-
"""Offline checks of the ODI UI kit's pure-Python parts (odishared.ui.severity, odishared.ui.fmt), and that every
kit XAML file parses as XML. Run: python dev_tools/verify_ui.py"""

import io
import os
import sys
import xml.etree.ElementTree as ET

HERE = os.path.dirname(os.path.abspath(__file__))
LIB = os.path.join(HERE, "..", "ODI.extension", "lib")
sys.path.insert(0, LIB)

from odishared.ui import fmt, severity as S   # noqa: E402

fails = []


def check(name, got, want):
    if got != want:
        fails.append(u"{0}: got {1!r}, want {2!r}".format(name, got, want))


class C(object):
    def __init__(self, **kw):
        self.__dict__.update(kw)


# severity: every tool's own word maps to one of four
for w, want in (("fail", S.FAIL), ("Fix", S.FAIL), ("missing", S.FAIL), ("warning", S.WARN), ("partial", S.WARN),
                ("pass", S.OK), ("OK", S.OK), ("covered", S.OK), ("note", S.INFO), ("far", S.INFO),
                ("whatever", S.INFO), (True, S.OK), (False, S.FAIL), (None, S.INFO)):
    check("of(%r)" % (w,), S.of(w), want)
check("of(check.severity)", S.of(C(severity="warn", ok=False)), S.WARN)
check("of(check.ok False)", S.of(C(ok=False)), S.FAIL)
check("of(check.ok True)", S.of(C(ok=True)), S.OK)
checks = [C(severity="ok"), C(severity="fail"), C(severity="info"), C(severity="warn"), C(severity="fail")]
check("order", [S.of(c) for c in sorted(checks, key=S.rank)], ["fail", "fail", "warn", "ok", "info"])
check("headline", S.headline(checks), u"2 to fix. 1 to look at.")
check("headline met", S.headline([C(severity="ok")]), u"Every check is met.")
check("headline none", S.headline([]), u"Nothing to check yet.")
check("worst", S.worst(checks), S.FAIL)
check("marks", [S.mark(k) for k in S.ORDER], [u"✗", u"!", u"✓", u"i"])
check("hex", S.hex_("fail"), u"#B91C1C")
for k in S.ORDER:
    check("dark differs " + k, S.rgb(k, True) != S.rgb(k, False), True)

# lengths
for v, want in ((90.5, "7'-6 1/2\""), (12.0, "1'-0\""), (0.125, "0'-0 1/8\""), (-6.0, "-0'-6\"")):
    check("ft_in(%r)" % v, fmt.ft_in(v), want)
for t, want in (("7'-6\"", 90.0), ("7' 6\"", 90.0), ("88\"", 88.0), ("7.5'", 90.0)):
    check("parse(%r)" % t, fmt.parse(t), want)
check("round trip", fmt.parse(fmt.ft_in(37.375)), 37.375)

# XAML
ui = os.path.join(LIB, "odishared", "ui")
for f in os.listdir(ui):
    if f.endswith(".xaml"):
        try:
            ET.parse(os.path.join(ui, f))
        except Exception as ex:
            fails.append(u"{0}: {1}".format(f, ex))

if fails:
    print(u"\n".join(u"FAIL " + f for f in fails))
    sys.exit(1)
print("verify_ui: all checks pass")
