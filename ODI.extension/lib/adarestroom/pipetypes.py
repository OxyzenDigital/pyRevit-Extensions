# -*- coding: utf-8 -*-
"""Revit's own pipe types for the drains and the water: "PVC - DWV" (PVC Sch 40: bend, sanitary tee, reducer,
coupling, plug) and "Standard" (copper), copied from the Plumbing template of the running Revit with their routing
preferences, segments and fittings. Copied once: a type of that name already in the project is used as it is.
The template is opened read-only and closed unsaved. When it is not there, the project's own types are used (the
tool says so). (Revit / IronPython.)"""

import os

from Autodesk.Revit.DB import (
    CopyPasteOptions,
    DuplicateTypeAction,
    Element,
    IDuplicateTypeNamesHandler,
    ElementTransformUtils,
    FilteredElementCollector,
    Transaction,
    TransactionStatus,
    Transform,
)

DWV = u"PVC - DWV"
WATER = u"Standard"
TEMPLATE = u"Plumbing-Default.rte"


class _UseProjects(IDuplicateTypeNamesHandler):
    """A fitting, segment or material of the same name already in the project: use the project's."""

    def OnDuplicateTypeNamesFound(self, args):
        return DuplicateTypeAction.UseDestinationTypes


def template_path(app):
    """The running Revit's imperial Plumbing template, else any of its languages', else None."""
    root = os.path.join(os.environ.get("ProgramData", r"C:\ProgramData"), "Autodesk",
                        "RVT {0}".format(app.VersionNumber), "Templates")
    for sub in ("English-Imperial", "English_I", "US Imperial"):
        p = os.path.join(root, sub, TEMPLATE)
        if os.path.isfile(p):
            return p
    if os.path.isdir(root):
        for sub in sorted(os.listdir(root)):
            p = os.path.join(root, sub, TEMPLATE)
            if os.path.isfile(p):
                return p
    return None


def _types(doc):
    from Autodesk.Revit.DB.Plumbing import PipeType
    return dict((Element.Name.GetValue(t), t) for t in FilteredElementCollector(doc).OfClass(PipeType))


def ensure(doc, app, notes, names=(DWV, WATER)):
    """Copy the template's pipe types named `names` that the project lacks. Own transaction; call it outside one.
    Returns {name: PipeType or None}."""
    have = _types(doc)
    missing = [n for n in names if n not in have]
    if not missing:
        return dict((n, have[n]) for n in names)
    path = template_path(app)
    if path is None:
        notes.append(u"Revit's Plumbing template ({0}) is not on this computer: the project's own pipe types are "
                     u"used.".format(TEMPLATE))
        return dict((n, have.get(n)) for n in names)
    src = None
    try:
        src = app.OpenDocumentFile(path)
        from System.Collections.Generic import List
        from Autodesk.Revit.DB import ElementId
        theirs = _types(src)
        ids = List[ElementId]([theirs[n].Id for n in missing if n in theirs])
        if ids.Count:
            t = Transaction(doc, "ODI pipe types from the Plumbing template")
            t.Start()
            try:
                cpo = CopyPasteOptions()
                cpo.SetDuplicateTypeNamesHandler(_UseProjects())
                ElementTransformUtils.CopyElements(src, ids, doc, Transform.Identity, cpo)
                t.Commit()
            except Exception:
                if t.GetStatus() == TransactionStatus.Started:
                    t.RollBack()
                raise
            notes.append(u"Pipe type(s) {0} copied from Revit's {1}.".format(
                u", ".join(u'"{0}"'.format(n) for n in missing if n in theirs), TEMPLATE))
        gone = [n for n in missing if n not in theirs]
        if gone:
            notes.append(u"Not in the template: {0}.".format(u", ".join(gone)))
    except Exception as ex:
        notes.append(u"Pipe types not copied from {0}: {1}".format(TEMPLATE, ex))
    finally:
        if src is not None:
            src.Close(False)
    have = _types(doc)
    return dict((n, have.get(n)) for n in names)
