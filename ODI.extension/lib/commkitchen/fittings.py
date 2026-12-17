# -*- coding: utf-8 -*-
"""How much pipe Revit's fittings take, inches from where the centrelines meet to where the pipe starts. The router, the
checks and the tests read these same numbers.

Measured on loose pipes in a blank project, Revit 2027 (27.4.0.31), template Default-Multi-discipline, with the pipe types
the tool uses. A project whose pipe types have other fitting families may differ: the builder counts every end left
unjoined, whatever the family. A size or joint that is not here was not measured: takes() gives None, and the check says so."""

MEASURED = u"Revit 2027 (27.4.0.31)"

# net -> the pipe type's fittings
KIND = {"gas": "steel", "cw": "copper", "hw": "copper", "grease": "dwv", "san": "dwv", "indirect": "dwv", "vent": "dwv"}

FAMILIES = {
    "steel": ("Elbow - Welded - Generic", "Tee - Welded - Generic", "Transition - Welded - Generic"),
    "copper": ("Elbow - Generic", "Tee - Generic", "Transition - Generic"),
    "dwv": ("Bend - PVC - Sch 40 - DWV", "Tee Sanitary - PVC - Sch 40 - DWV", "Reducer - PVC - Sch 40 - DWV", "ODI - Wye - DWV"),
}

ELBOW = {
    "steel": {0.375: 0.52, 0.5: 0.58, 0.75: 0.71, 1.0: 0.98, 1.25: 1.26, 1.5: 1.50, 2.0: 2.01, 2.5: 2.52, 3.0: 2.99},
    "copper": {0.375: 0.50, 0.5: 0.56, 0.75: 0.69, 1.0: 0.81, 1.25: 0.94, 1.5: 1.06, 2.0: 1.31},
    "dwv": {0.75: 1.80, 1.5: 2.44, 2.0: 3.06, 3.0: 4.56, 4.0: 5.62},
}
ELBOW45 = {
    "steel": {0.375: 0.32, 0.5: 0.45, 0.75: 0.71, 1.0: 0.98, 1.25: 1.26, 1.5: 1.50, 2.0: 2.01, 2.5: 2.52, 3.0: 2.99},
    "copper": {0.375: 0.21, 0.5: 0.23, 0.75: 0.28, 1.0: 0.34, 1.25: 0.39, 1.5: 0.44, 2.0: 0.54},
    "dwv": {0.75: 1.23, 1.5: 1.81, 2.0: 2.25, 3.0: 3.25, 4.0: 3.94},
}
# the run: first connector, second connector; the branch
TEE = {
    "steel": dict((d, (x, x, x)) for d, x in {0.375: 1.34, 0.5: 0.98, 0.75: 1.14, 1.0: 1.50, 1.25: 1.89, 1.5: 2.24, 2.0: 2.52,
                                             2.5: 2.99, 3.0: 3.39}.items()),
    "copper": dict((d, (x, x, x)) for d, x in {0.375: 0.75, 0.5: 0.81, 0.75: 0.94, 1.0: 1.06, 1.25: 1.19, 1.5: 1.31,
                                              2.0: 1.56}.items()),
    "dwv": {0.75: (1.80, 0.96, 1.80), 1.5: (2.44, 1.69, 2.44), 2.0: (3.06, 2.13, 3.06), 3.0: (4.56, 3.31, 4.56),
            4.0: (5.62, 4.00, 5.63)},
}
WYE = {2.0: (2.7, 1.7, 3.1), 3.0: (3.8, 2.3, 4.4), 4.0: (4.9, 2.9, 5.7)}      # upstream, downstream, branch (2", 3" or the main's)
WYE_BRANCH = {2.0: (1.5, 2.0), 3.0: (2.0, 3.0), 4.0: (2.0, 3.0, 4.0)}
# a reducer, by its larger end (the smaller one does not matter, drains apart)
REDUCER = {
    "steel": {0.5: 3.07, 0.75: 1.50, 1.0: 2.01, 1.25: 2.01, 1.5: 2.52, 2.0: 2.99, 2.5: 3.50, 3.0: 3.50},
    "copper": {0.5: 0.16, 0.75: 0.22, 1.0: 0.28, 1.25: 0.34, 1.5: 0.41, 2.0: 0.53},
}
REDUCER_DWV = {(1.5, 0.75): 1.54, (2.0, 0.75): 2.02, (2.0, 1.5): 1.97, (3.0, 0.75): 2.97, (3.0, 1.5): 3.28, (3.0, 2.0): 3.13,
               (4.0, 0.75): 3.92, (4.0, 1.5): 4.01, (4.0, 2.0): 3.88, (4.0, 3.0): 4.19}
# a bend between two sizes is made at the smaller one with a reducer on the larger pipe, except these, made at the larger
BEND_AT_LARGER = ((0.5, 0.375), (0.75, 0.375), (0.75, 0.5), (1.0, 0.75), (1.25, 1.0))


def reducer(net, a, b):
    """Length of the reducer between sizes a and b; 0 when they are the same; None when not measured."""
    a, b = max(a, b), min(a, b)
    if a - b < 0.01:
        return 0.0
    k = KIND.get(net)
    if k == "dwv":
        return REDUCER_DWV.get((a, b))
    return REDUCER.get(k, {}).get(a) if b in ELBOW.get(k, {}) else None


def _sum(*xs):
    return None if None in xs else sum(xs)


def straight(net, a, b):
    """(off pipe a, off pipe b), a the larger: the reducer lies on the larger pipe, as the builder joins them."""
    r = reducer(net, a, b)
    return None if r is None else (r, 0.0)


def bend(net, a, b, angle=90.0):
    """(off pipe a, off pipe b), a the larger. angle: how far the line turns; between the two measured, the longer."""
    k = KIND.get(net)
    t = (ELBOW45 if angle <= 47.0 else ELBOW).get(k, {})
    r = reducer(net, a, b)
    if a - b > 0.01 and k != "dwv" and (a, b) in BEND_AT_LARGER:
        got = (t.get(a), _sum(t.get(a), r))
    else:
        got = (_sum(t.get(b), r), t.get(b))
    return None if None in got else got


def tee(net, a, b, c):
    """(off the run's first pipe a, its second b, the branch c); a is the largest. A smaller one gets a reducer."""
    t = TEE.get(KIND.get(net), {}).get(a)
    if t is None or max(b, c) > a + 0.01:
        return None
    got = (t[0], _sum(t[1], reducer(net, a, b)), _sum(t[2], reducer(net, a, c)))
    return None if None in got else got


def wye(a, c):
    """(off the main upstream, downstream, off the branch c) at the 45 degree wye."""
    return WYE[a] if c in WYE_BRANCH.get(a, ()) else None


def link(net, main, dia):
    """The shortest piece from a tee on a `main` to a bend, both with the reducer to `dia`; what is not measured is guessed
    long (the check then names it)."""
    t, e = tee(net, max(main, dia), max(main, dia), dia), bend(net, dia, dia)
    return (t[2] if t else 4.0 * max(main, dia)) + (e[0] if e else 2.0 * dia)
