# -*- coding: utf-8 -*-
"""Lengths as the windows show and read them: 7'-6 1/2" (nearest 1/8"). Pure Python, no Revit.
(From commkitchen.catalog, where they were first written.)"""

import re


def ft_in(inches):
    """Format inches as 7'-6 1/2" (nearest 1/8")."""
    if inches is None:
        return "-"
    neg = inches < 0
    v = abs(inches)
    eighths = int(round(v * 8.0))
    ft = eighths // 96
    rem = eighths - ft * 96
    whole = rem // 8
    frac = rem - whole * 8
    frac_s = ""
    if frac:
        num, den = frac, 8
        while num % 2 == 0:
            num //= 2
            den //= 2
        frac_s = " {0}/{1}".format(num, den)
    s = "{0}'-{1}{2}\"".format(ft, whole, frac_s)
    return "-" + s if neg else s


def parse(text, bare="ft"):
    """Inches from 7'-4", 7' 4", 88", 7.5', 7 4 (feet inches) or a bare number in `bare` units. None if not a length."""
    import re
    t = (text or u"").strip().replace(u"’", "'").replace(u"”", '"').replace("''", '"')
    if not t:
        return None
    num = r"(\d+(?:\.\d*)?|\.\d+)"
    frac = r"(?:\s*[- ]?\s*(\d+)\s*/\s*(\d+))?"

    def val(n, a=None, b=None):
        v = float(n)
        if a and b and float(b) != 0:
            v += float(a) / float(b)
        return v
    m = re.match(r"^" + num + r"\s*'\s*-?\s*(?:" + num + frac + r"\s*\"?)?$", t)
    if m:
        return float(m.group(1)) * 12.0 + (val(m.group(2), m.group(3), m.group(4)) if m.group(2) else 0.0)
    m = re.match(r"^" + num + frac + r"\s*\"$", t)
    if m:
        return val(m.group(1), m.group(2), m.group(3))
    m = re.match(r"^(\d+)\s+" + num + frac + r"$", t)
    if m:
        return float(m.group(1)) * 12.0 + val(m.group(2), m.group(3), m.group(4))
    m = re.match(r"^" + num + r"$", t)
    if m:
        return float(m.group(1)) * (12.0 if bare == "ft" else 1.0)
    return None
