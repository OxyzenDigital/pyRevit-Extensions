# -*- coding: utf-8 -*-
"""Prepare Family for walk-in coolers: a vendor unit cooler or condensing unit placed instead of the ODI one.

The process is odishared/prepfamily.py. The cooler tool makes one type per catalog model in whichever family is used
and sets its size (through ODI Width / Depth / Height, when the family has them), capacity and power; the family is
placed on a face or plane, so it is made work-plane based. (Revit / IronPython.)"""

from Autodesk.Revit.DB import FamilyPlacementType

from odishared import prepfamily as PF

UNIT_COOLER, CONDENSING_UNIT = "unit_cooler", "condensing_unit"
ITEMS = [(UNIT_COOLER, u"Unit cooler (evaporator)"), (CONDENSING_UNIT, u"Condensing unit (air-cooled, on the roof)")]
ODI = {UNIT_COOLER: "ODI - Unit Cooler", CONDENSING_UNIT: "ODI - Air-Cooled Condensing Unit"}
WORDS = {UNIT_COOLER: ("unit cooler", "evap", "uc-", "low profile", "lp"),
         CONDENSING_UNIT: ("condens", "cu-", "compressor", "outdoor")}
_state = {"res": None}


def use(resources_dir):
    """The cooler tool's _Resources: where the records are."""
    _state["res"] = resources_dir


def record(key):
    return PF.load(_state["res"]).get(key) if _state["res"] else None


def family(doc, odi_name):
    """The family to place for an ODI family name: the prepared one (loaded when needed), else None."""
    for k, n in ODI.items():
        if n == odi_name:
            r = record(k)
            return PF.load_family(doc, _state["res"], r) if r else None
    return None


def guess(sym):
    k = PF.item_of(sym)
    if k in ODI:
        return k
    low = u"{0} {1}".format(sym.FamilyName, PF.type_name(sym)).lower()
    for k, words in WORDS.items():
        if any(w in low for w in words):
            return k
    return None


def run(resources_dir):
    use(resources_dir)
    PF.run(resources_dir, u"cooler tool", ITEMS, guess,
           (FamilyPlacementType.OneLevelBased, FamilyPlacementType.WorkPlaneBased), lambda k: True, front=True)
