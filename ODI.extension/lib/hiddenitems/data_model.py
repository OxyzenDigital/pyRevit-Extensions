# -*- coding: utf-8 -*-
"""
ViewModels for Unhide Items. No Revit API calls; runs under IronPython 2.7 and
CPython 3 (see dev_tools/verify_hiddenitems.py).

Data flow:
    revit_io.scan_view() -> list of record dicts -> HiddenItemsViewModel.load()
    -> Roots (HiddenNode tree) -> ui.xaml bindings
    ui.xaml check boxes -> HiddenNode.IsChecked -> HiddenItemsViewModel.checked
    -> checked_records() -> revit_io.unhide_records()

Record keys:
    key      unique string, stable between scans
    kind     "element", "category", "switch", "filter" or "workset"
    path     group labels above the row, below the section
    label    row text
    detail   secondary row text
    note     why the item may stay invisible once unhidden ("" when nothing)
    locked   why the item cannot be unhidden here ("" when it can)
"""

try:
    import clr
    clr.AddReference("System")
    from System.ComponentModel import INotifyPropertyChanged, PropertyChangedEventArgs
except Exception:
    class INotifyPropertyChanged(object):
        pass

    class PropertyChangedEventArgs(object):
        def __init__(self, name):
            self.PropertyName = name


SCOPE_ALL = "all"
SCOPE_ELEMENTS = "elements"
SCOPE_CATEGORIES = "categories"
SCOPE_OTHER = "other"

SECTIONS = [
    (SCOPE_ELEMENTS, u"Hidden by element", ("element",)),
    (SCOPE_CATEGORIES, u"Hidden by category", ("category", "switch")),
    (SCOPE_OTHER, u"Hidden by filter or workset", ("filter", "workset")),
]

_SECTION_OF_KIND = dict((kind, sec[0]) for sec in SECTIONS for kind in sec[2])
_SECTION_TITLE = dict((sec[0], sec[1]) for sec in SECTIONS)

_NOUNS = [
    ("element", u"element", u"elements"),
    ("category", u"category", u"categories"),
    ("switch", u"main switch", u"main switches"),
    ("filter", u"filter", u"filters"),
    ("workset", u"workset", u"worksets"),
]


def describe_counts(counts):
    """{"element": 3, "category": 1} -> "3 elements, 1 category"."""
    parts = []
    for kind, one, many in _NOUNS:
        n = counts.get(kind, 0)
        if n:
            parts.append(u"{} {}".format(n, one if n == 1 else many))
    return u", ".join(parts)


def count_kinds(records):
    counts = {}
    for rec in records:
        counts[rec["kind"]] = counts.get(rec["kind"], 0) + 1
    return counts


def matches(rec, words):
    """True when every search word occurs somewhere in the record."""
    text = rec.get("_search")
    if text is None:
        parts = list(rec["path"]) + [rec["label"], rec["detail"], rec["note"]]
        text = rec["_search"] = u" ".join(parts).lower()
    for word in words:
        if word not in text:
            return False
    return True


class ViewModelBase(INotifyPropertyChanged):
    def __init__(self):
        self._handlers = []

    def add_PropertyChanged(self, handler):
        self._handlers.append(handler)

    def remove_PropertyChanged(self, handler):
        if handler in self._handlers:
            self._handlers.remove(handler)

    def notify(self, *names):
        if not self._handlers:
            return
        for name in names:
            for handler in list(self._handlers):
                handler(self, PropertyChangedEventArgs(name))


class HiddenNode(ViewModelBase):
    """One row: a group when it has no record, otherwise a single item.

    Groups keep the records below them, so counting and checking need no rows.
    The item rows of a group are only made when the tree asks for them.
    """

    def __init__(self, owner, label, path, parent=None, record=None):
        ViewModelBase.__init__(self)
        self._owner = owner
        self._label = label
        self.path = path
        self.parent = parent
        self.record = record
        self.recs = [] if record is None else [record]
        self.groups = []
        self._items = None
        self._is_expanded = False
        self._is_selected = path == owner.selected_path
        # (checked, checkable, total) over self.recs
        self._counts = None

    @property
    def Label(self):
        return self._label

    @property
    def Children(self):
        if self.groups or self.record is not None:
            return self.groups
        if self._items is None:
            self._items = [
                HiddenNode(self._owner, r["label"], self.path + (r["key"],), self, r)
                for r in self.recs]
        return self._items

    @property
    def IsGroup(self):
        return self.record is None

    @property
    def Detail(self):
        if self.record is not None:
            return self.record["detail"]
        checked, _, total = self.counts()
        if checked:
            return u"{} of {}".format(checked, total)
        return u"{}".format(total)

    @property
    def Note(self):
        if self.record is None:
            return u""
        return self.record["locked"] or self.record["note"]

    @property
    def HasNote(self):
        return bool(self.Note)

    @property
    def IsCheckable(self):
        return self.counts()[1] > 0

    @property
    def IsChecked(self):
        checked, checkable, _ = self.counts()
        if not checked:
            return False
        return True if checked == checkable else None

    @IsChecked.setter
    def IsChecked(self, value):
        self._owner.set_checked(self, bool(value))

    @property
    def IsExpanded(self):
        return self._is_expanded

    @IsExpanded.setter
    def IsExpanded(self, value):
        value = bool(value)
        if value != self._is_expanded:
            self._is_expanded = value
            self._owner.remember_expanded(self)
            self.notify("IsExpanded")

    @property
    def IsSelected(self):
        return self._is_selected

    @IsSelected.setter
    def IsSelected(self, value):
        value = bool(value)
        if value != self._is_selected:
            self._is_selected = value
            if value:
                self._owner.selected_path = self.path
            elif self._owner.selected_path == self.path:
                self._owner.selected_path = None
            self.notify("IsSelected")

    def counts(self):
        if self._counts is None:
            checked = self._owner.checked
            on = can = 0
            for rec in self.recs:
                if not rec["locked"]:
                    can += 1
                    if rec["key"] in checked:
                        on += 1
            self._counts = (on, can, len(self.recs))
        return self._counts

    def walk(self):
        """This row and the rows made so far below it."""
        rows = [self]
        for row in rows:
            rows.extend(row.groups or row._items or ())
        return rows

    def records(self):
        return self.recs


class HiddenItemsViewModel(ViewModelBase):
    def __init__(self):
        ViewModelBase.__init__(self)
        self.records = []
        self.checked = set()
        self.expanded = {}
        self.selected_path = None
        self._by_key = {}
        self._shown_keys = set()
        self._roots = []
        self._scope = SCOPE_ELEMENTS
        self._search = u""
        self._view_name = u""
        self._banner = u""
        self._status = u""
        self._temp_active = False
        self._reveal_on = False
        self._can_reveal = False
        self._has_view = False
        self._busy = False
        self._with_categories = False
        self._select_after = True

    # -- data ------------------------------------------------------------

    def load(self, scan, keep_checks=True):
        """Show a new scan; checks survive for rows that are still there."""
        self.records = scan["records"]
        self._by_key = dict([(r["key"], r) for r in self.records])
        if keep_checks:
            self.checked &= set([r["key"] for r in self.records if not r["locked"]])
        else:
            self.checked = set()
        self._view_name = scan["view_name"]
        self._has_view = scan["has_view"]
        self._banner = scan["banner"]
        self.set_modes(scan)
        self.rebuild()
        self.notify("ViewName", "Banner", "HasBanner",
                    "PillAll", "PillElements", "PillCategories", "PillOther")

    def set_modes(self, modes):
        """Show the temporary modes of the view, from revit_io.view_modes()."""
        self._temp_active = modes["temp_active"]
        self._reveal_on = modes["reveal_on"]
        self._can_reveal = modes["can_reveal"]
        self.notify("TempActive", "RevealText", "CanReveal")

    def drop(self, records):
        """Take unhidden items off the list without a new scan."""
        gone = set([r["key"] for r in records])
        self.records = [r for r in self.records if r["key"] not in gone]
        self._by_key = dict([(r["key"], r) for r in self.records])
        self.checked -= gone
        self.rebuild()
        self.notify("PillAll", "PillElements", "PillCategories", "PillOther")

    def shown_records(self):
        words = self._search.lower().split()
        rows = self.records
        if self._scope != SCOPE_ALL:
            rows = [r for r in rows if _SECTION_OF_KIND[r["kind"]] == self._scope]
        if words:
            rows = [r for r in rows if matches(r, words)]
        return rows

    def checked_records(self):
        checked = self.checked
        return [r for r in self.records if r["key"] in checked]

    def rebuild(self):
        selected_path = self.selected_path
        searching = bool(self._search.strip())
        roots = []
        groups = {}

        def group(path, parent):
            label = path[-1] if len(path) > 1 else _SECTION_TITLE[path[0]]
            node = HiddenNode(self, label, path, parent)
            # the element list starts as a summary by category, the short
            # category, filter and workset lists start open
            default = len(path) == 1 or path[0] != SCOPE_ELEMENTS
            node._is_expanded = searching or self.expanded.get(path, default)
            (parent.groups if parent is not None else roots).append(node)
            return node

        def chain(section, labels):
            """The group rows above an item, outermost first."""
            path = (section,)
            paths = [path] if self._scope == SCOPE_ALL else []
            for label in labels:
                path += (label,)
                paths.append(path)
            nodes = []
            for path in paths:
                if path not in groups:
                    groups[path] = group(path, nodes[-1] if nodes else None)
                nodes.append(groups[path])
            return nodes

        shown = self.shown_records()
        chains = {}
        for rec in shown:
            where = (_SECTION_OF_KIND[rec["kind"]], rec["path"])
            nodes = chains.get(where)
            if nodes is None:
                nodes = chains[where] = chain(*where)
            for node in nodes:
                node.recs.append(rec)

        self._shown_keys = set([r["key"] for r in shown])
        self._roots = roots
        self.notify("Roots")
        # the tree clears the selection of the rows it drops
        self.selected_path = selected_path
        self._notify_summary()

    def walk(self):
        """All rows made so far; items of groups never opened are not among them."""
        rows = []
        for root in self._roots:
            rows.extend(root.walk())
        return rows

    # -- checks and expansion ---------------------------------------------

    def set_checked(self, node, value):
        self._apply_checked([node], value)

    def set_all_checked(self, value):
        """Check or uncheck every row the tab and the search leave listed."""
        self._apply_checked(self._roots, value)

    def _apply_checked(self, nodes, value):
        touched = []
        for node in nodes:
            keys = [r["key"] for r in node.recs if not r["locked"]]
            if value:
                self.checked.update(keys)
            else:
                self.checked.difference_update(keys)
            touched.extend(node.walk())
            parent = node.parent
            while parent is not None:
                touched.append(parent)
                parent = parent.parent
        for item in touched:
            item._counts = None
        for item in touched:
            item.notify("IsChecked", "Detail")
        self._notify_summary()

    def remember_expanded(self, node):
        if not self._search.strip():
            self.expanded[node.path] = node.IsExpanded

    def set_all_expanded(self, value):
        selected_path = self.selected_path
        rows = self.walk()
        for node in rows:
            if node.IsGroup:
                node._is_expanded = value
                self.remember_expanded(node)
        # a new list redraws the tree once; opening rows one by one makes it
        # lay out again for each, seconds on a long list
        self._roots = list(self._roots)
        self.notify("Roots")
        for node in rows:
            if node.path == selected_path:
                node.IsSelected = True

    def _notify_summary(self):
        self.notify("UnhideText", "CanUnhide", "CheckedText", "HasRows",
                    "EmptyText", "IsEmpty")

    # -- bound properties -------------------------------------------------

    @property
    def Roots(self):
        return self._roots

    @property
    def Scope(self):
        return self._scope

    @Scope.setter
    def Scope(self, value):
        if value != self._scope:
            self._scope = value
            self.notify("IsElementsTab", "IsCategoriesTab", "IsOtherTab", "IsAllTab")
            self.rebuild()

    @property
    def IsElementsTab(self):
        return self._scope == SCOPE_ELEMENTS

    @IsElementsTab.setter
    def IsElementsTab(self, value):
        if value:
            self.Scope = SCOPE_ELEMENTS

    @property
    def IsCategoriesTab(self):
        return self._scope == SCOPE_CATEGORIES

    @IsCategoriesTab.setter
    def IsCategoriesTab(self, value):
        if value:
            self.Scope = SCOPE_CATEGORIES

    @property
    def IsOtherTab(self):
        return self._scope == SCOPE_OTHER

    @IsOtherTab.setter
    def IsOtherTab(self, value):
        if value:
            self.Scope = SCOPE_OTHER

    @property
    def IsAllTab(self):
        return self._scope == SCOPE_ALL

    @IsAllTab.setter
    def IsAllTab(self, value):
        if value:
            self.Scope = SCOPE_ALL

    @property
    def SearchText(self):
        return self._search

    @SearchText.setter
    def SearchText(self, value):
        value = value or u""
        if value != self._search:
            self._search = value
            self.notify("SearchText", "HasSearch", "NoSearch")
            self.rebuild()

    @property
    def HasSearch(self):
        return bool(self._search)

    @property
    def NoSearch(self):
        return not self._search

    @property
    def ViewName(self):
        return self._view_name

    @property
    def Banner(self):
        return self._banner

    @property
    def HasBanner(self):
        return bool(self._banner)

    @property
    def TempActive(self):
        return self._temp_active

    @property
    def RevealOn(self):
        return self._reveal_on

    @property
    def RevealText(self):
        return u"Stop revealing" if self._reveal_on else u"Reveal hidden"

    @property
    def CanReveal(self):
        return self._can_reveal

    def _pill(self, title, scope):
        n = len([r for r in self.records
                 if scope in (SCOPE_ALL, _SECTION_OF_KIND[r["kind"]])])
        return u"{} ({})".format(title, n)

    @property
    def PillElements(self):
        return self._pill(u"Elements", SCOPE_ELEMENTS)

    @property
    def PillCategories(self):
        return self._pill(u"Categories", SCOPE_CATEGORIES)

    @property
    def PillOther(self):
        return self._pill(u"Filters & worksets", SCOPE_OTHER)

    @property
    def PillAll(self):
        return self._pill(u"All", SCOPE_ALL)

    @property
    def HasRows(self):
        return bool(self._roots)

    @property
    def IsEmpty(self):
        return not self._roots

    @property
    def EmptyText(self):
        if self._roots:
            return u""
        if not self._has_view:
            return u"Open a plan, section, 3D, sheet or other graphical view."
        if self._search.strip():
            return u"Nothing on this tab matches the search."
        text = {
            SCOPE_ELEMENTS: u"No elements are hidden by element in this view.",
            SCOPE_CATEGORIES: u"No categories are hidden in this view.",
            SCOPE_OTHER: u"No filters or worksets hide anything in this view.",
            SCOPE_ALL: u"Nothing is hidden in this view.",
        }[self._scope]
        if self.records:
            text += u"\nOther tabs list {}.".format(
                describe_counts(count_kinds(self.records)))
        return text

    @property
    def CanUnhide(self):
        return bool(self.checked) and not self._busy

    @property
    def UnhideText(self):
        by_key = self._by_key
        counts = describe_counts(count_kinds([by_key[k] for k in self.checked]))
        return u"Unhide " + counts if counts else u"Unhide"

    @property
    def CheckedText(self):
        away = len(self.checked - self._shown_keys)
        if not away:
            return u""
        return u"Includes {} checked but not listed now".format(away)

    @property
    def Busy(self):
        return self._busy

    @Busy.setter
    def Busy(self, value):
        self._busy = bool(value)
        self.notify("CanUnhide")

    @property
    def StatusMessage(self):
        return self._status

    @StatusMessage.setter
    def StatusMessage(self, value):
        self._status = value or u""
        self.notify("StatusMessage")

    @property
    def WithCategories(self):
        return self._with_categories

    @WithCategories.setter
    def WithCategories(self, value):
        self._with_categories = bool(value)
        self.notify("WithCategories")

    @property
    def SelectAfter(self):
        return self._select_after

    @SelectAfter.setter
    def SelectAfter(self, value):
        self._select_after = bool(value)
        self.notify("SelectAfter")
