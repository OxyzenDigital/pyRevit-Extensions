# -*- coding: utf-8 -*-
"""Pipe and duct helpers any ODI tool can reuse: pick or copy a type that has fittings, find connectors, join pipes,
and commit a network without dialogs (quiet). Everything runs in the caller's transaction. (Revit / IronPython.)"""

from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BuiltInParameter,
    ElementId,
    FailureProcessingResult,
    FailureSeverity,
    FilteredElementCollector,
    IFailuresPreprocessor,
)

DROPPED = []                     # (what failed, element description) removed at commit: shown in the notes


class Swallow(IFailuresPreprocessor):
    """Warnings (pipe slightly off axis, connections) are dismissed; an error on a pipe, duct or fitting (a piece
    too short for its fittings) deletes that piece, so the rest of the network still commits."""

    def PreprocessFailures(self, fa):
        doc = fa.GetDocument()
        drop = []
        for f in list(fa.GetFailureMessages()):
            if f.GetSeverity() == FailureSeverity.Warning:
                fa.DeleteWarning(f)
                continue
            for i in f.GetFailingElementIds():
                e = doc.GetElement(i)
                what = u""
                try:
                    c = e.LookupParameter("Comments")
                    what = (c.AsString() or u"") if c is not None else u""
                    cv = e.Location.Curve
                    what += u" L=%.1fin" % (cv.Length * 12.0)
                    p0, p1 = cv.GetEndPoint(0), cv.GetEndPoint(1)
                    what += u" (%.1f, %.1f, %.1f)-(%.1f, %.1f, %.1f)" % (p0.X * 12, p0.Y * 12, p0.Z * 12,
                                                                       p1.X * 12, p1.Y * 12, p1.Z * 12)
                except Exception:
                    pass
                DROPPED.append((f.GetDescriptionText(), what))
                drop.append(i)
        if drop:
            fa.DeleteElements(List[ElementId](drop))
            return FailureProcessingResult.ProceedWithCommit
        return FailureProcessingResult.Continue


def quiet(t):
    o = t.GetFailureHandlingOptions()
    o.SetFailuresPreprocessor(Swallow())
    t.SetFailureHandlingOptions(o)


def name_of(e):
    try:
        return e.Name
    except Exception:
        p = e.get_Parameter(BuiltInParameter.SYMBOL_NAME_PARAM)
        return p.AsString() if p is not None else u""


def has_fittings(pt):
    try:
        from Autodesk.Revit.DB import RoutingPreferenceRuleGroupType as G
        rpm = pt.RoutingPreferenceManager
        return rpm.GetNumberOfRules(G.Elbows) > 0 and rpm.GetNumberOfRules(G.Junctions) > 0
    except Exception:
        return True


def pick(types, words, need=None):
    for w in words:
        for t in types:
            if w.lower() in name_of(t).lower() and (need is None or need(t)):
                return t
    for t in types:
        if need is None or need(t):
            return t
    return types[0] if types else None


def copy_type(doc, src, name):
    for t in FilteredElementCollector(doc).OfClass(src.GetType()):
        if name_of(t) == name:
            return t
    try:
        return src.Duplicate(name)
    except Exception:
        return src


# ---------------------------------------------------------------------------
# Connectors
# ---------------------------------------------------------------------------
def connectors(elem):
    try:
        cm = elem.ConnectorManager
    except Exception:
        cm = None
    if cm is None:
        try:
            cm = elem.MEPModel.ConnectorManager
        except Exception:
            cm = None
    if cm is None:
        return []
    return list(cm.Connectors)


def nearest(elem, p, free=True):
    best, bd = None, None
    for c in connectors(elem):
        try:
            if free and c.IsConnected:
                continue
            d = c.Origin.DistanceTo(p)
        except Exception:
            continue
        if bd is None or d < bd:
            best, bd = c, d
    return best, (bd if bd is not None else 1e9)


def join(doc, cs, dirs):
    """Fitting where 2 or 3 pipe ends meet. cs: connectors, dirs: unit vectors (x, y, z) leaving the point."""
    def dot(i, j):
        return sum(a * b for a, b in zip(dirs[i], dirs[j]))
    if len(cs) == 2:
        return doc.Create.NewElbowFitting(cs[0], cs[1])
    for i, j, br in ((0, 1, 2), (0, 2, 1), (1, 2, 0)):
        if dot(i, j) < -0.97:
            if cs[i].Radius < cs[j].Radius:          # the larger run end first (reducing tee)
                i, j = j, i
            return doc.Create.NewTeeFitting(cs[i], cs[j], cs[br])
    raise Exception(u"tee without a straight run")
