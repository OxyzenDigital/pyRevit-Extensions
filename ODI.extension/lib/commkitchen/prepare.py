# -*- coding: utf-8 -*-
"""Prepare Family for kitchens: a vendor family placed instead of the ODI family of an equipment item.

The process is odishared/prepfamily.py. Here: the kitchen items, and how the tool takes the records up -
apply() plans with their real sizes, resolve() places them, symbol_of() / turn_of() give the type and the turn.
What the kitchen needs (loads, pipe sizes, clearances, hood rules) stays in the catalog, by item. (Revit / IronPython.)"""

from Autodesk.Revit.DB import FamilyPlacementType

from commkitchen import catalog as C
from commkitchen.drainage import dfu_of
from odishared import params as PA
from odishared import prepfamily as PF

_state = {"data": {}, "orig": {}}


def apply(resources_dir):
    """Put the real sizes of the prepared families into the catalog (the ODI default for items without one)."""
    data = PF.load(resources_dir)
    o = _state["orig"]
    for k, eq in C.EQUIP.items():
        o.setdefault(k, (eq.w, eq.d, eq.h, eq.dfu))
        eq.w, eq.d, eq.h, eq.dfu = o[k]
        r = data.get(k)
        if r:
            eq.w, eq.d, eq.h = r["w"], r["d"], r["h"]
            eq.dfu = dfu_of(r.get("params", {}).get(PA.DFU), eq.dfu)
    _state["data"] = data
    return data


def current():
    return _state["data"]


def resolve(doc, resources_dir, fams, notes):
    """Swap the ODI families in fams ({ODI family name: Family}) for the prepared ones, loading them when needed."""
    apply(resources_dir)
    for k, r in _state["data"].items():
        eq = C.EQUIP.get(k)
        if eq is None:
            continue
        f = PF.load_family(doc, resources_dir, r)
        if f is None:
            notes.append(u"{0}: {1} is neither in the project nor in _Resources\\Standards; the ODI family was used."
                         .format(eq.Label, r["family"]))
        else:
            fams[eq.family] = f
            sym = symbol_of(doc, f)                 # the family's own DFU, edited in Revit after it was prepared
            if sym is not None:
                eq.dfu = dfu_of(PA.get_text(sym, PA.DFU), eq.dfu)
    return fams


def dfu_values(key):
    """What Prepare Family writes into a vendor family of the item: its DFU per drain outlet (IPC Table 709.1)."""
    eq = C.EQUIP.get(key)
    if eq is None or not (eq.drain or eq.dfu):
        return {}
    return {PA.DFU: u"{0:g}".format(eq.dfu or 0.0)}


def _rec(fam_name):
    return next((r for r in _state["data"].values() if r["family"] == fam_name), None)


def symbol_of(doc, fam):
    """The type to place of a family: the prepared type, else the first."""
    return PF.symbol(doc, fam, _rec(fam.Name))


def turn_of(fam_name):
    """Degrees the family is turned so its front faces the room like the ODI families (local -Y)."""
    return (_rec(fam_name) or {}).get("turn", 0)


def guess(sym):
    """The item it is: its ODI Family Item first, then its names."""
    k = PF.item_of(sym)
    return k if k in C.EQUIP else C.recognize(u"{0} : {1}".format(sym.FamilyName, PF.type_name(sym)))


def run(resources_dir):
    apply(resources_dir)
    items = [(k, e.Label) for k, e in C.EQUIP.items()]
    try:                                        # the coffee station shares the button and the standards
        from coffeestation import prepare as CS
        items += CS.items()
    except Exception:
        CS = None
    PF.run(resources_dir, u"kitchen and coffee station tools", items,
           lambda sym: (CS.guess(sym) if CS is not None else None) or guess(sym),
           (FamilyPlacementType.OneLevelBased, FamilyPlacementType.WorkPlaneBased), lambda k: False,
           after=lambda: apply(resources_dir), fmt=C.fmt_ft_in, values=dfu_values)
