# -*- coding: utf-8 -*-
"""Room finishes: the 6x6 red quarry tile floor. (Revit / IronPython; inside a transaction.)"""

import math

import clr
clr.AddReference("System")
from System.Collections.Generic import List

from Autodesk.Revit.DB import (
    BuiltInParameter,
    Color,
    CompoundStructure,
    CompoundStructureLayer,
    CurveLoop,
    EndCapCondition,
    FillGrid,
    FillPattern,
    FillPatternElement,
    FillPatternHostOrientation,
    FillPatternTarget,
    FilteredElementCollector,
    Floor,
    FloorType,
    Line,
    Material,
    MaterialFunctionAssignment,
    OpeningWrappingCondition,
    UV,
    XYZ,
)

from odishared.mepkit import name_of

IN = 1.0 / 12.0
TILE_TYPE = u"ODI - CK Quarry Tile 6x6 Red"
TILE_MAT = u"ODI - CK Quarry Tile Red"
PATTERN = u'ODI - 6"x6" Tile'
COMMENT = u"ODI Kitchen: 6x6 red quarry tile floor (FDA 6-201.11 / 6-201.13, coved base)"


def _pattern(doc, size=6.0):
    for f in FilteredElementCollector(doc).OfClass(FillPatternElement):
        if name_of(f) == PATTERN:
            return f.Id
    fp = FillPattern(PATTERN, FillPatternTarget.Model, FillPatternHostOrientation.ToHost)
    grids = List[FillGrid]()
    for ang in (0.0, math.pi / 2.0):
        g = FillGrid()
        g.Angle, g.Offset, g.Origin = ang, size * IN, UV(0.0, 0.0)
        grids.Add(g)
    fp.SetFillGrids(grids)
    return FillPatternElement.Create(doc, fp).Id


def _material(doc):
    for m in FilteredElementCollector(doc).OfClass(Material):
        if m.Name == TILE_MAT:
            return m.Id
    m = doc.GetElement(Material.Create(doc, TILE_MAT))
    m.Color = Color(158, 62, 48)
    try:
        m.SurfaceForegroundPatternId = _pattern(doc)
        m.SurfaceForegroundPatternColor = Color(90, 40, 32)
    except Exception:
        pass
    return m.Id


def tile_type(doc):
    base = None
    for ft in FilteredElementCollector(doc).OfClass(FloorType):
        if name_of(ft) == TILE_TYPE:
            return ft
        try:
            if base is None and ft.GetCompoundStructure() is not None and not ft.IsFoundationSlab:
                base = ft
        except Exception:
            pass
    if base is None:
        return None
    ft = base.Duplicate(TILE_TYPE)
    layers = List[CompoundStructureLayer]()
    layers.Add(CompoundStructureLayer(0.5 * IN, MaterialFunctionAssignment.Finish1, _material(doc)))
    cs = CompoundStructure.CreateSimpleCompoundStructure(layers)
    cs.EndCap = EndCapCondition.NoEndCap
    cs.OpeningWrapping = getattr(OpeningWrappingCondition, "None")
    ft.SetCompoundStructure(cs)
    return ft


def tile_floor(doc, sc, fr, notes):
    """The tile over the room, its top at the level."""
    ft = tile_type(doc)
    if ft is None:
        notes.append(u"No floor type in the project: tile floor skipped.")
        return None
    z = fr.level.Elevation
    from commkitchen import layout as L
    ps = [fr.pt(u, v) for u, v in L.outline(sc.cfg, sc.W, sc.D)]
    loop = CurveLoop()
    for a, b in zip(ps, ps[1:] + ps[:1]):
        loop.Append(Line.CreateBound(XYZ(a.X, a.Y, z), XYZ(b.X, b.Y, z)))
    try:
        fl = Floor.Create(doc, List[CurveLoop]([loop]), ft.Id, fr.level.Id)
        p = fl.get_Parameter(BuiltInParameter.FLOOR_HEIGHTABOVELEVEL_PARAM)
        if p is not None and not p.IsReadOnly:
            p.Set(0.0)
        fl.get_Parameter(BuiltInParameter.ALL_MODEL_INSTANCE_COMMENTS).Set(COMMENT)
        return fl
    except Exception as ex:
        notes.append(u"Tile floor not made: {0}".format(ex))
        return None
