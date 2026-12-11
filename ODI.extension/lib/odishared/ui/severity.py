# -*- coding: utf-8 -*-
"""One meaning for a check's result in every ODI window: its word, mark, order and colour (light and dark).
Pure Python, no Revit, no WPF.

    of(x)            "fail" | "warn" | "ok" | "info" for a check, a severity string or a tool's own word
    rank(x)          sort key: fail first, info last
    mark(x)          ✗ ! ✓ i
    word(x)          "To fix", "To look at", "Met", "Note"
    rgb(x, dark)     (r, g, b) of the text
    headline(checks) "2 to fix. 1 to look at." / "Every check is met."
"""

FAIL, WARN, OK, INFO = "fail", "warn", "ok", "info"
ORDER = (FAIL, WARN, OK, INFO)

MARK = {FAIL: u"✗", WARN: u"!", OK: u"✓", INFO: u"i"}
WORD = {FAIL: u"To fix", WARN: u"To look at", OK: u"Met", INFO: u"Note"}

# text colours; the light set is what Coffee Station, Commercial Kitchen and the cooler already show
LIGHT = {FAIL: (185, 28, 28), WARN: (180, 83, 9), OK: (21, 128, 61), INFO: (55, 65, 81)}
DARK = {FAIL: (252, 165, 165), WARN: (253, 224, 71), OK: (110, 231, 183), INFO: (209, 213, 219)}

# what the tools called them before
_ALIAS = {
    "fail": FAIL, "failed": FAIL, "error": FAIL, "fix": FAIL, "bad": FAIL, "missing": FAIL,
    "warn": WARN, "warning": WARN, "partial": WARN, "look": WARN,
    "ok": OK, "pass": OK, "passed": OK, "met": OK, "covered": OK,
    "info": INFO, "note": INFO, "far": INFO,
}


def of(x):
    """Severity of a check object (its .severity, else .ok), a string, or a bool (True = met)."""
    if x is None:
        return INFO
    if isinstance(x, bool):
        return OK if x else FAIL
    s = getattr(x, "severity", None)
    if s is None and not isinstance(x, (str, type(u""))):
        ok = getattr(x, "ok", None)
        return INFO if ok is None else (OK if ok else FAIL)
    s = x if s is None else s
    return _ALIAS.get(str(s).strip().lower(), INFO)


def rank(x):
    return ORDER.index(of(x))


def mark(x):
    return MARK[of(x)]


def word(x):
    return WORD[of(x)]


def rgb(x, dark=False):
    return (DARK if dark else LIGHT)[of(x)]


def hex_(x, dark=False):
    return u"#{0:02X}{1:02X}{2:02X}".format(*rgb(x, dark))


def counts(checks):
    out = dict((k, 0) for k in ORDER)
    for c in checks or ():
        out[of(c)] += 1
    return out


def headline(checks):
    """The one line above the window's list: what is left to do."""
    n = counts(checks)
    parts = []
    if n[FAIL]:
        parts.append(u"{0} to fix.".format(n[FAIL]))
    if n[WARN]:
        parts.append(u"{0} to look at.".format(n[WARN]))
    if parts:
        return u" ".join(parts)
    return u"Every check is met." if n[OK] else u"Nothing to check yet."


def worst(checks):
    """The worst severity among the checks (INFO when there are none)."""
    found = [of(c) for c in checks or ()]
    for k in ORDER:
        if k in found:
            return k
    return INFO
