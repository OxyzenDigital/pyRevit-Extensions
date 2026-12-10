# -*- coding: utf-8 -*-
"""Checks the Unhide Items view model outside Revit: python dev_tools/verify_hiddenitems.py"""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "ODI.extension", "lib"))

from hiddenitems import data_model as dm


def rec(kind, uid, path, label, locked=u"", note=u""):
    return {"key": "%s:%s" % (kind, uid), "kind": kind, "id": uid, "path": tuple(path),
            "label": label, "detail": u"ID %s" % uid, "note": note, "locked": locked,
            "off_category": None}


RECORDS = [
    rec("element", 1, ("Doors", "Single : 36"), "36"),
    rec("element", 2, ("Doors", "Single : 36"), "36"),
    rec("element", 3, ("Walls", "Basic : 6in"), "6in", note=u"category is off"),
    rec("category", -5, ("Model categories",), "Mass"),
    rec("category", -6, ("Model categories",), "Parts", locked=u"set by view template"),
    rec("filter", 9, ("View filters",), "Ducts"),
]


def scan(records):
    return {"records": records, "view_name": "L1", "has_view": True, "banner": "",
            "temp_active": False, "reveal_on": False, "can_reveal": True, "key": 1}


def fresh():
    vm = dm.HiddenItemsViewModel()
    vm.load(scan(list(RECORDS)))
    return vm


def main():
    vm = fresh()
    assert [r.Label for r in vm.Roots] == ["Doors", "Walls"], "opens on elements"
    assert not vm.Roots[0].IsExpanded and vm.PillCategories == "Categories (2)"

    vm.set_all_checked(True)
    assert vm.UnhideText == "Unhide 3 elements", "select all stays on the open tab"
    doors = vm.Roots[0]
    doors.Children[0].Children[0].IsChecked = False
    assert doors.IsChecked is None and doors.Detail == "1 of 2"
    doors.IsChecked = True
    assert doors.IsChecked is True and doors.Children[0].Children[0].IsChecked is True

    vm.SearchText = "wall 6in"
    assert [r.Label for r in vm.Roots] == ["Walls"] and vm.Roots[0].IsExpanded
    vm.set_all_checked(False)
    assert vm.UnhideText == "Unhide 2 elements", "deselect all only touches matches"
    assert vm.CheckedText.startswith("Includes 2")
    vm.SearchText = ""
    assert not vm.Roots[1].IsExpanded, "expansion returns after a search"

    vm.set_all_expanded(True)
    assert all([n.IsExpanded for n in vm.walk() if n.IsGroup])
    vm.Roots[1].IsSelected = True
    vm.load(scan(RECORDS[1:]))
    assert vm.Roots[0].IsExpanded and vm.Roots[1].IsSelected, "a rescan keeps the state"
    assert vm.checked == set(["element:2"]), "checks of vanished rows are dropped"
    vm.set_all_expanded(False)
    assert not any([n.IsExpanded for n in vm.walk()])

    vm = fresh()
    vm.Scope = dm.SCOPE_CATEGORIES
    vm.set_all_checked(True)
    assert vm.checked == set(["category:-5"]), "template-controlled rows stay unchecked"
    assert vm.Roots[0].IsChecked is True and not vm.Roots[0].Children[1].IsCheckable
    vm.Scope = dm.SCOPE_ALL
    assert [r.Label for r in vm.Roots] == [s[1] for s in dm.SECTIONS]

    vm.load(scan([RECORDS[3]]))
    vm.Scope = dm.SCOPE_ELEMENTS
    assert vm.IsEmpty and "Other tabs list 1 category" in vm.EmptyText
    print("Unhide Items view model: OK")


if __name__ == "__main__":
    main()
