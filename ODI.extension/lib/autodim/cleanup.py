# -*- coding: utf-8 -*-
"""Clean Up Annotations window: a preview of every move over the active view, then Apply (one undo).

The view is read once (tidy_io.read); the plan is worked out again whenever an option changes (pure, quick).
Nothing is written until Apply. The window is modeless: Apply writes in Revit's API context and the window stays
open on the result; Refresh reads the active view again. Clicking a move in the list or on the preview zooms Revit
to it and selects it. Dragging an item on the preview moves it in Revit (one undo each); Clean Up then leaves it
where it was put."""

import os
import traceback

import clr
import System
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
from System.Windows import Point, FontWeights
from System.Windows.Controls import ComboBoxItem, ListBoxItem, TextBlock, Canvas
from System.Windows.Media import (BrushConverter, DoubleCollection, PathFigure, PathGeometry, PolyLineSegment,
                                  RotateTransform)
from System.Windows.Shapes import Path, Ellipse
from System.Windows.Input import Keyboard, ModifierKeys

from pyrevit import forms, revit, script, HOST_APP
from pyrevit.revit import events

from autodim import tidy as TD
from autodim import tidy_io as TI
from autodim import textfit as TF
from autodim import revit_io as IO

try:
    import odi_theme
except Exception:
    odi_theme = None

_bc = BrushConverter()
COLORS = {
    False: {"model": "#D1D5DB", "line_old": "#A3A3A3", "line_new": "#2563EB", "text_ok": "#16A34A",
            "text_bad": "#DC2626", "text_model": "#D97706", "ann_old": "#A3A3A3", "ann_new": "#C026D3",
            "arrow": "#C026D3", "room": "#E5E7EB", "host": "#0EA5E9", "link": "#0EA5E9", "missing": "#DC2626",
            "label": "#111827", "room_fill": "#1460A5FA", "room_pick": "#3360A5FA",
            "mark": "#EA580C", "mark_fill": "#22EA580C", "door": "#6B7280"},
    True: {"model": "#4B5563", "line_old": "#737373", "line_new": "#60A5FA", "text_ok": "#4ADE80",
           "text_bad": "#F87171", "text_model": "#FBBF24", "ann_old": "#737373", "ann_new": "#E879F9",
           "arrow": "#E879F9", "room": "#374151", "host": "#38BDF8", "link": "#38BDF8", "missing": "#F87171",
           "label": "#F3F4F6", "room_fill": "#1A60A5FA", "room_pick": "#4060A5FA",
           "mark": "#FB923C", "mark_fill": "#33FB923C", "door": "#9CA3AF"},
}
SPACINGS = ((u'1/4"', 0.25), (u'3/8"', 0.375), (u'1/2"', 0.5))
ENVVAR_KEY = "ODI_CLEANUP_ANNOTATIONS"
WINDOW_POS_KEY = "ODI_CleanUpAnnotations"
ZOOM_PAD_IN = 1.5           # paper inches around an item when zooming Revit to it
ZOOM_MIN_IN = 4.0           # the zoomed area is at least this wide on paper, so the item reads at a sensible size


def TD_same(a, b, tol=1e-3):
    return all(abs(x - y) <= tol for x, y in zip(a, b))


def _ui_doc():
    try:
        return HOST_APP.uiapp.ActiveUIDocument
    except Exception:
        return None


def _labels(data):
    """Names for the moves list (Revit API: call in API context). {("annot", id) | ("text", key) | ("string", id):
    text}."""
    out = {}
    for i, e in data["tags"].items():
        t = u""
        for attr in ("TagText", "Text"):
            try:
                t = getattr(e, attr)
                break
            except Exception:
                continue
        t = (t or u"").replace(u"\r", u" ").replace(u"\n", u" ").strip()
        room = None
        for attr in ("TaggedLocalRoomId", "TaggedLocalSpaceId", "TaggedLocalAreaId"):   # room / space / area tags
            try:
                rid = getattr(e, attr)
                room = e.Document.GetElement(rid) if rid is not None else None
                if room is not None:
                    break
            except Exception:
                continue
        if room is not None:
            try:
                from Autodesk.Revit.DB import BuiltInParameter as _B
                nm = room.get_Parameter(_B.ROOM_NAME)
                no = room.get_Parameter(_B.ROOM_NUMBER)
                t = u" ".join(x for x in ((nm.AsString() if nm else u""), (no.AsString() if no else u"")) if x) or t
            except Exception:
                pass
        try:
            cat = e.Category.Name
        except Exception:
            cat = u"Annotation"
        out[("annot", i)] = u"{0}: {1}".format(cat, t[:40]) if t else cat
        out[("raw", i)] = t
    for st in data["strings"]:
        vals = []
        for t in st.texts:
            fr = data["frames"].get(t.key)
            v = u""
            try:
                v = fr[0].ValueString if fr else u""
            except Exception:
                pass
            out[("text", t.key)] = u"Dimension text " + (v or u"")
            out[("raw", t.key)] = v or u""
            vals.append(v)
        out[("string", st.id)] = u"Dimension string " + u", ".join(x for x in vals[:3] if x) + \
            (u", ..." if len(vals) > 3 else u"")
    return out

BODY = u"""
    <Grid Background="{DynamicResource WindowBrush}">
        <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
        <Grid.ColumnDefinitions><ColumnDefinition Width="260"/><ColumnDefinition Width="*"/></Grid.ColumnDefinitions>
        <Border Grid.Row="0" Grid.ColumnSpan="2" Background="{DynamicResource ToolbarBrush}"
                BorderBrush="{DynamicResource BorderBrush}" BorderThickness="0,0,0,1" Padding="12,8">
            <StackPanel Orientation="Horizontal">
                <TextBlock x:Name="view_title" FontSize="15" FontWeight="SemiBold"/>
                <TextBlock x:Name="view_sub" Margin="12,3,0,0" Foreground="{DynamicResource TextLightBrush}"/>
            </StackPanel>
        </Border>
        <Border Grid.Row="1" Grid.Column="0" BorderBrush="{DynamicResource BorderBrush}" BorderThickness="0,0,1,0">
            <ScrollViewer VerticalScrollBarVisibility="Auto" Padding="12,0,12,12">
                <StackPanel>
                    <TextBlock Style="{StaticResource Header}" Text="Clean up"/>
                    <CheckBox x:Name="do_space" Content="Space parallel dimension strings" IsChecked="True" Margin="0,2"/>
                    <StackPanel Orientation="Horizontal" Margin="20,2,0,4">
                        <TextBlock Text="Spacing on paper:" VerticalAlignment="Center" Margin="0,0,6,0"/>
                        <ComboBox x:Name="spacing_combo" Width="70"/>
                    </StackPanel>
                    <CheckBox x:Name="do_text" Content="Dimension text clear" IsChecked="True" Margin="0,2"/>
                    <CheckBox x:Name="do_annots" Content="Tags and text notes clear" IsChecked="True" Margin="0,2"/>
                    <CheckBox x:Name="only_sel" Content="Only the selected elements" IsChecked="False" Margin="0,8,0,2"/>
                    <TextBlock Style="{StaticResource Header}" Text="Align"/>
                    <TextBlock x:Name="align_hint" Style="{StaticResource Hint}" TextWrapping="Wrap"
                               Text="Ctrl+click dimension strings on the preview (the first is the line the others join), then Align."/>
                    <Button x:Name="align_btn" Content="Align strings" Margin="0,4,0,0" IsEnabled="False"
                            ToolTip="Move the picked parallel strings onto the first one's line (one undo). Strings over the same stretch are refused."/>
                    <TextBlock Style="{StaticResource Header}" Text="Room and door numbers"/>
                    <ComboBox x:Name="num_mode" Margin="0,2"
                              ToolTip="Along the street: the corridor takes the level's base number, rooms on the left of its walk odd, on the right even. Keep: rooms keep their numbers and the doors follow them."/>
                    <StackPanel Orientation="Horizontal" Margin="0,4,0,2">
                        <TextBlock Text="Level starts at:" VerticalAlignment="Center" Margin="0,0,6,0"/>
                        <TextBox x:Name="num_base" Width="60"
                                 ToolTip="The corridor's number on this level (level 1: 100, level 2: 200)."/>
                    </StackPanel>
                    <CheckBox x:Name="num_existing" Content="Existing doors too" IsChecked="False" Margin="0,2"
                              ToolTip="Off: doors built before the view's phase keep their marks."/>
                    <TextBlock x:Name="num_hint" Style="{StaticResource Hint}" TextWrapping="Wrap"/>
                    <Button x:Name="num_btn" Content="Apply numbers" Margin="0,4,0,4" IsEnabled="False"
                            ToolTip="Set the room numbers and door marks listed below (one undo)."/>
                    <ListBox x:Name="num_list" MaxHeight="200" Background="{DynamicResource ControlBrush}"
                             BorderBrush="{DynamicResource BorderBrush}" Foreground="{DynamicResource TextBrush}"
                             ScrollViewer.HorizontalScrollBarVisibility="Disabled"/>
                    <TextBlock Style="{StaticResource Header}" Text="Result"/>
                    <TextBlock x:Name="summary" Style="{StaticResource Hint}"/>
                    <TextBlock Style="{StaticResource Header}" Text="To fix - click one to see it in Revit"/>
                    <Button x:Name="add_tags_btn" Content="Add the missing tags" Margin="0,0,0,6"
                            ToolTip="Tag the untagged elements the tag rules ask for (as Auto Dimension's Tags tab), each placed clear of the others. One undo."/>
                    <ListBox x:Name="moves_list" MaxHeight="260" Background="{DynamicResource ControlBrush}"
                             BorderBrush="{DynamicResource BorderBrush}" Foreground="{DynamicResource TextBrush}"
                             ScrollViewer.HorizontalScrollBarVisibility="Disabled"/>
                    <TextBlock Style="{StaticResource Header}" Text="Legend"/>
                    <StackPanel x:Name="legend_panel"/>
                    <TextBlock Style="{StaticResource Header}" Text="Rules"/>
                    <TextBlock Style="{StaticResource Hint}" Text="Pinned elements never move.&#x0a;Strings over the same stretch are stacked out from what they measure, nearest one first.&#x0a;Text goes clear of other text and lines, and of walls and fixtures where a spot allows.&#x0a;A tag moved far from its element gets a leader.&#x0a;Wheel: zoom. Drag empty space: pan.&#x0a;Click an item: Revit zooms to it and selects it (a tag with the element it tags).&#x0a;Drag an item: move it in Revit; Clean Up then leaves it there.&#x0a;The window follows the active view; on a sheet, select a viewport."/>
                </StackPanel>
            </ScrollViewer>
        </Border>
        <Border x:Name="host" Grid.Row="1" Grid.Column="1" ClipToBounds="True" Background="{DynamicResource ControlBrush}">
            <Canvas x:Name="world"/>
        </Border>
        <Border Grid.Row="2" Grid.ColumnSpan="2" Background="{DynamicResource FooterBrush}"
                BorderBrush="{DynamicResource BorderBrush}" BorderThickness="0,1,0,0" Padding="12,8">
            <DockPanel>
                <StackPanel DockPanel.Dock="Right" Orientation="Horizontal">
                    <Button x:Name="refresh_btn" Content="Refresh" Margin="0,0,8,0"
                            ToolTip="Read the active view again (after editing it, or to work on another view)"/>
                    <Button x:Name="cancel_btn" Content="Close" Margin="0,0,8,0"/>
                    <Button x:Name="apply_btn" Content="Apply" Style="{StaticResource PrimaryButtonStyle}" MinWidth="110"/>
                </StackPanel>
                <TextBlock x:Name="status_text" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
            </DockPanel>
        </Border>
    </Grid>
</Window>
"""


def _ok_view(v):
    from Autodesk.Revit.DB import ViewType
    try:
        return not v.IsTemplate and v.ViewType not in (ViewType.ThreeD, ViewType.Schedule, ViewType.DrawingSheet,
                                                       ViewType.ProjectBrowser, ViewType.SystemBrowser,
                                                       ViewType.Internal, ViewType.Undefined)
    except Exception:
        return False


def resolve_view(uidoc, ask=True):
    """(view, None) or (None, why). The active view; on a sheet, the view of the selected viewport, else the sheet's
    only view, else (ask) the one picked from a list."""
    from Autodesk.Revit.DB import ViewType
    doc = uidoc.Document
    v = uidoc.ActiveView
    if v.ViewType != ViewType.DrawingSheet:
        return (v, None) if _ok_view(v) else (None, u"Open a plan, section, elevation or detail view, or a sheet.")
    vps = [doc.GetElement(i) for i in v.GetAllViewports()]
    views = [(vp, doc.GetElement(vp.ViewId)) for vp in vps if vp is not None]
    views = [(vp, x) for vp, x in views if x is not None and _ok_view(x)]
    if not views:
        return None, u"This sheet has no plan, section, elevation or detail view on it."
    sel = set(i.Value for i in uidoc.Selection.GetElementIds())
    pick = [x for vp, x in views if vp.Id.Value in sel]
    if len(pick) == 1:
        return pick[0], None
    if len(views) == 1:
        return views[0][1], None
    if not ask:
        return None, u"This sheet has {0} views: select a viewport, then Refresh.".format(len(views))
    names = sorted(x.Name for _vp, x in views)
    got = forms.SelectFromList.show(names, title=u"Clean Up Annotations: which view on this sheet?",
                                    button_name=u"Clean up this view")
    if not got:
        return None, u"No view picked."
    return [x for _vp, x in views if x.Name == got][0], None


def _sheet_of(doc, view):
    """(sheet, viewport) the view is placed on, or (None, None)."""
    from Autodesk.Revit.DB import FilteredElementCollector, Viewport
    for vp in FilteredElementCollector(doc).OfClass(Viewport):
        if vp.ViewId == view.Id:
            return doc.GetElement(vp.SheetId), vp
    return None, None


def _element_name(doc, eid):
    from Autodesk.Revit.DB import BuiltInParameter
    from autodim import revit_io as IO
    e = doc.GetElement(IO.to_id(eid))
    if e is None:
        return u"element {0}".format(eid)
    try:
        cat = e.Category.Name
    except Exception:
        cat = u"Element"
    name = u""
    for bip in (BuiltInParameter.ROOM_NAME, BuiltInParameter.ALL_MODEL_TYPE_NAME,
                BuiltInParameter.SYMBOL_NAME_PARAM, BuiltInParameter.ELEM_TYPE_PARAM):
        try:
            p = e.get_Parameter(bip)
            if p is not None and p.HasValue:
                name = p.AsString() or p.AsValueString() or u""
                if name:
                    break
        except Exception:
            continue
    return u"{0}: {1}".format(cat, name) if name else cat


def zoom_box(view, box):
    """A model box grown to at least ZOOM_MIN_IN on paper, with ZOOM_PAD_IN around it: (x0, y0, x1, y1)."""
    ft = view.Scale / 12.0             # model feet per paper inch
    pad, half = ZOOM_PAD_IN * ft, ZOOM_MIN_IN * ft / 2.0
    cx, cy = (box[0] + box[2]) / 2.0, (box[1] + box[3]) / 2.0
    return (min(box[0] - pad, cx - half), min(box[1] - pad, cy - half),
            max(box[2] + pad, cx + half), max(box[3] + pad, cy + half))


def _ui_views(uidoc):
    return dict((IO.eid(uv.ViewId), uv) for uv in uidoc.GetOpenUIViews())


def _overlap(a, b):
    """Overlap area of two (x0, y0, x1, y1) boxes."""
    w = min(a[2], b[2]) - max(a[0], b[0])
    h = min(a[3], b[3]) - max(a[1], b[1])
    return w * h if w > 0 and h > 0 else 0.0


def _main_title(uidoc):
    """Revit's main window title ("... - [file - Sheet: A-103 - NAME]"), or u"" when it cannot be read."""
    try:
        import ctypes
        h = uidoc.Application.MainWindowHandle
        buf = ctypes.create_unicode_buffer(512)
        ctypes.windll.user32.GetWindowTextW(h.ToInt64() if hasattr(h, "ToInt64") else h, buf, 512)
        return buf.value or u""
    except Exception:
        return u""


def activated_on(doc, uidoc, act, uvs):
    """(sheet, viewport) when `act` is a viewport activated on its sheet, else None. Revit then lists the
    activated view's window, not the sheet's, and reports it in sheet coordinates times the view's scale (not
    model coordinates). The API has no flag for it: Revit's main window title names the sheet while one of its
    viewports is activated (it names the view when the view is open on its own); failing that, the window
    shows the title block (x scale) rather than the view's crop."""
    sheet, vp = _sheet_of(doc, act)
    aid = IO.eid(act.Id)
    if sheet is None or IO.eid(sheet.Id) in uvs or aid not in uvs:
        return None
    title = _main_title(uidoc)                  # Revit's title names the sheet while a viewport is activated
    if title:
        return (sheet, vp) if u"Sheet: {0} - {1}".format(sheet.SheetNumber, sheet.Name) in title else None
    try:
        c = uvs[aid].GetZoomCorners()
        win = (min(c[0].X, c[1].X), min(c[0].Y, c[1].Y), max(c[0].X, c[1].X), max(c[0].Y, c[1].Y))
    except Exception:
        return None
    sc = float(act.Scale or 1)
    from Autodesk.Revit.DB import BuiltInCategory, FilteredElementCollector
    tb = FilteredElementCollector(doc, sheet.Id).OfCategory(BuiltInCategory.OST_TitleBlocks).FirstElement()
    bb = tb.get_BoundingBox(sheet) if tb is not None else None
    if bb is not None:
        paper = (bb.Min.X * sc, bb.Min.Y * sc, bb.Max.X * sc, bb.Max.Y * sc)
    else:
        ol = vp.GetBoxOutline()
        paper = (ol.MinimumPoint.X * sc, ol.MinimumPoint.Y * sc, ol.MaximumPoint.X * sc, ol.MaximumPoint.Y * sc)
    crop = IO.crop_box_rect(act)
    crop = (crop[0][0], crop[0][1], crop[1][0], crop[1][1]) if crop else None
    if crop is None:
        return (sheet, vp) if _overlap(win, paper) > 0 else None
    return (sheet, vp) if _overlap(win, paper) > _overlap(win, crop) else None


def zoom_to(uidoc, view, box):
    """Zoom Revit to a model box (x0, y0, x1, y1) of the view:
    - the sheet showing it is the active view: on the sheet, through the viewport;
    - a viewport of that sheet is activated (this view's or another's): in the activated window, whose
      coordinates are sheet coordinates times the activated view's scale;
    - else in the view itself, opened when it is not active.
    "sheet" or "view" where Revit zoomed; None lets the caller fall back to ShowElements."""
    from Autodesk.Revit.DB import XYZ
    doc = uidoc.Document
    x0, y0, x1, y1 = box
    act = uidoc.ActiveView
    uvs = _ui_views(uidoc)
    vid = IO.eid(view.Id)
    aid = IO.eid(act.Id)
    sheet, vp = _sheet_of(doc, view)
    if sheet is not None:
        sid = IO.eid(sheet.Id)
        pts = [IO.sheet_point(vp, view, (x, y)) for x in (x0, x1) for y in (y0, y1)]
        if aid == sid and sid in uvs:                       # the sheet is the active view
            a = XYZ(min(q.X for q in pts), min(q.Y for q in pts), 0)
            b = XYZ(max(q.X for q in pts), max(q.Y for q in pts), 0)
            uvs[sid].ZoomAndCenterRectangle(a, b)
            return "sheet"
        on = activated_on(doc, uidoc, act, uvs)
        if on is not None and IO.eid(on[0].Id) == sid:      # a viewport of this sheet is activated
            sc = float(act.Scale or 1)
            a = XYZ(min(q.X for q in pts) * sc, min(q.Y for q in pts) * sc, 0)
            b = XYZ(max(q.X for q in pts) * sc, max(q.Y for q in pts) * sc, 0)
            uvs[aid].ZoomAndCenterRectangle(a, b)
            return "sheet"
    if aid != vid:
        uidoc.ActiveView = view
        uvs = _ui_views(uidoc)
    uv = uvs.get(vid)
    if uv is None:
        return None
    fr = IO.view_frame(view)
    uv.ZoomAndCenterRectangle(IO._pt3(fr, (x0, y0), 0.0), IO._pt3(fr, (x1, y1), 0.0))
    return "view"


def read_view(doc, view):
    """Everything the window shows (Revit API context): Clean Up's data, names for the list, each tag's host
    (element tagged), and the elements the tag rules say still need a tag (plans)."""
    data = TI.read(doc, view)
    labels = _labels(data)
    hosts = {}
    for t, rec in (data.get("place") or {}).items():
        eid, ebox = rec[0], rec[1]
        hosts[t] = (eid, ebox)
        if ("host", eid) not in labels:
            labels[("host", eid)] = _element_name(doc, eid)
    for t, n in (data.get("typ") or {}).items():
        if t in hosts:
            hosts[n] = hosts[t]
    for rid in (data.get("loops") or {}):
        labels[("room", rid)] = _element_name(doc, rid)
    missing, disc, rules = [], None, []
    try:
        from autodim import assist_io as AIO, tags_io as TGI, tags as TG, revit_io as IO
        if IO.is_checkable(view):            # plans, elevations and sections
            disc = AIO.view_profile(doc, view)[0]
            snap = TGI.snapshot(doc, view, disc)
            for key, label, on, _miss, _done, note in snap["rows"]:
                if not on or note:
                    continue
                rules.append(key)
                todo, _m, _d = TG.needed(TG.RULE_BY_KEY[key], snap["targets"].get(key, []))
                for tg in todo:
                    n = len(getattr(tg, "members", None) or []) or 1
                    missing.append({"rule": label, "eid": tg.eid, "pt": tuple(tg.pt[:2]), "box": tg.box,
                                    "label": tg.label, "n": n})
                    labels[("host", tg.eid)] = tg.label or _element_name(doc, tg.eid)
    except Exception:
        pass
    nums = None
    try:
        from autodim import numbering_io as NIO
        nums = NIO.read(doc, view)
    except Exception:
        nums = None
    try:
        from autodim import revit_io as IO
        doors = IO.opening_graphics(doc, view)
    except Exception:
        doors = []
    return {"data": data, "labels": labels, "hosts": hosts, "missing": missing, "disc": disc, "tag_rules": rules,
            "numbers": nums, "doors": doors}


def _xaml():
    """The Auto Dimension window's resources (brushes, styles) with this window's body."""
    src = open(os.path.join(os.path.dirname(__file__), "assistant.xaml"), "rb").read().decode("utf-8")
    head = src[:src.index(u"</Window.Resources>") + len(u"</Window.Resources>")]
    head = head.replace(u'Title="ODI Auto Dimension"', u'Title="ODI Manage Annotations"')
    head = head.replace(u'Width="1280"', u'Width="1100"').replace(u'Height="800"', u'Height="720"')
    return head + BODY


def _brush(h):
    return _bc.ConvertFromString(h)


class CleanupWindow(forms.WPFWindow):

    def apply_contrast_foregrounds(self):
        """Off: our brushes are set by the theme."""

    def __init__(self, doc, view, bundle, selection):
        forms.WPFWindow.__init__(self, _xaml(), literal_string=True, handle_esc=True, set_owner=True)
        self.doc, self.view, self.selection = doc, view, selection
        self.view_id = view.Id
        self.doc_title = doc.Title
        self.fixed = set()              # items placed by hand: Clean Up leaves them
        self._take(view, bundle)
        self.closing = False
        self.busy = False
        self.picked = None              # the item clicked: highlighted in the preview
        self.down_at = None             # (point, item key or None) where the mouse went down
        self.drag_key = None            # the item being dragged, and its offset (model feet)
        self.drag_off = (0.0, 0.0)
        self.res = None
        self.opts = {}
        self.dark = False
        if odi_theme is not None:
            try:
                self.dark = bool(odi_theme.resolve_is_dark(u"Auto"))
                odi_theme.apply_window_theme(self, self.dark)
            except Exception:
                pass
        self.s, self.tx, self.ty = 1.0, 0.0, 0.0
        self.drag = None
        self._titles()
        for label, v in SPACINGS:
            it = ComboBoxItem()
            it.Content = label
            it.Tag = v
            self.spacing_combo.Items.Add(it)
        self.spacing_combo.SelectedIndex = 1
        self.only_sel.IsEnabled = bool(selection)
        self.only_sel.IsChecked = bool(selection)
        self._legend()
        for cb in (self.do_space, self.do_text, self.do_annots, self.only_sel):
            cb.Click += self._changed
        self.spacing_combo.SelectionChanged += self._changed
        self.apply_btn.Click += self._apply
        self.refresh_btn.Click += self._refresh
        self.cancel_btn.Click += lambda s, e: self.Close()
        self.moves_list.SelectionChanged += self._on_list
        self.PreviewKeyDown += self._on_key
        self._nudge = None              # (key, (dx, dy)) pressed and not yet written
        self._nudge_timer = None
        self.add_tags_btn.Click += self._add_tags
        for label in (u"Number rooms along the street", u"Keep room numbers (doors follow)"):
            self.num_mode.Items.Add(label)
        self.num_mode.SelectedIndex = 0
        self.num_base.Text = u"{0}".format(self.nums["base"]) if self.nums else u""
        self.num_mode.SelectionChanged += self._num_changed
        self.num_existing.Click += self._num_changed
        self.num_base.LostFocus += self._num_changed
        self.num_btn.Click += self._apply_numbers
        self.num_list.SelectionChanged += self._on_num_list
        self.align_btn.Click += self._align
        self.multi = []                 # string ids Ctrl+clicked for Align, in order
        self.Closed += self._on_closed
        try:
            events.handle("view-activated")(self._on_view_activated)
        except Exception:
            pass
        try:
            script.restore_window_position(self, WINDOW_POS_KEY)
        except Exception:
            pass
        self.host.SizeChanged += lambda s, e: self._fit_and_draw()
        self.host.MouseWheel += self._wheel
        self.host.MouseLeftButtonDown += self._down
        self.host.MouseMove += self._move
        self.host.MouseLeftButtonUp += self._up
        self._compute()

    def _take(self, view, b):
        """Use a fresh read of `view` (read_view's bundle)."""
        self.view = view
        self.data, self.labels, self.hosts = b["data"], b["labels"], b["hosts"]
        self.missing, self.disc, self.tag_rules = b["missing"], b["disc"], b["tag_rules"]
        self.nums = b.get("numbers")
        self.door_g = b.get("doors") or []
        self.num_res = None
        if hasattr(self, "num_base"):
            self.num_base.Text = u"{0}".format(self.nums["base"]) if self.nums else u""
        self._mark_fixed(self.data)
        self.multi = [i for i in getattr(self, "multi", []) if any(st.id == i for st in self.data["strings"])]

    def _titles(self):
        self.view_title.Text = self.view.Name
        self.view_sub.Text = u"{0} dimension strings, {1} tags and notes, {2} untagged, 1:{3}".format(
            len(self.data["strings"]), len(self.data["annots"]), len(self.missing), self.view.Scale)
        self.add_tags_btn.Visibility = System.Windows.Visibility.Visible if self.missing else \
            System.Windows.Visibility.Collapsed
        self.add_tags_btn.Content = u"Add the missing tags ({0})".format(len(self.missing))

    def _on_closed(self, sender, args):
        self.closing = True
        try:
            script.save_window_position(self, WINDOW_POS_KEY)
        except Exception:
            pass
        try:
            script.set_envvar(ENVVAR_KEY, None)
        except Exception:
            pass

    # ---------------------------------------------------------------- Revit context
    def _ui(self, fn):
        if self.closing:
            return
        if self.Dispatcher.CheckAccess():
            fn()
        else:
            self.Dispatcher.BeginInvoke(System.Action(fn))

    def _in_revit(self, label, work, done=None):
        """Run work(uidoc) in Revit's API context, then done(result) on the window thread."""
        if self.busy:
            self.status_text.Text = u"Busy - one moment."
            return
        self.busy = True
        self.status_text.Text = label
        self.apply_btn.IsEnabled = False

        def run():
            res, err = None, None
            try:
                uidoc = _ui_doc()
                if uidoc is None:
                    raise Exception(u"No open document.")
                res = work(uidoc)
            except Exception:
                err = traceback.format_exc()

            def back():
                self.busy = False
                if err:
                    self.status_text.Text = u"Failed: " + err.strip().splitlines()[-1]
                    self.apply_btn.IsEnabled = bool(self.res and self._n_moves())
                elif done:
                    done(res)
                else:
                    self.apply_btn.IsEnabled = bool(self.res and self._n_moves())
            self._ui(back)
        if not events.execute_in_revit_context(run):
            self.busy = False
            self.status_text.Text = u"Revit is busy - finish the current command and try again."
            self.apply_btn.IsEnabled = bool(self.res and self._n_moves())

    def _same_doc(self, uidoc):
        if uidoc.Document.Title != self.doc_title:
            raise Exception(u"Switch back to {0} first (or Refresh to work on this one).".format(self.doc_title))
        return uidoc.Document

    def _n_moves(self):
        r = self.res
        return len(r["strings"]) + len(r["texts"]) + len(r["annots"])

    # ---------------------------------------------------------------- plan
    def _changed(self, sender, e):
        self._compute()
        self._draw()

    def _compute(self):
        it = self.spacing_combo.SelectedItem
        self.opts = {"space": bool(self.do_space.IsChecked), "text": bool(self.do_text.IsChecked),
                     "annots": bool(self.do_annots.IsChecked),
                     "spacing_in": it.Tag if it is not None else 0.375}
        self.data["only"] = set(self.selection) if (self.only_sel.IsChecked and self.selection) else None
        self.res = TI.plan(self.data, self.opts)
        r = self.res
        n = len(r["strings"]) + len(r["texts"]) + len(r["annots"])
        lines = [u"Overlaps: {0} now, {1} after.".format(r["before"], r["after"]),
                 u"Strings moved apart: {0}".format(len(r["strings"])),
                 u"Dimension texts moved: {0}".format(len(r["texts"])),
                 u"Tags and notes moved: {0}".format(len(r["annots"]))]
        if r["on_model"]:
            lines.append(u"On a wall or fixture (no clear spot): {0}".format(len(r["on_model"])))
        if r["stuck"]:
            lines.append(u"No clear spot, left where they are: {0}".format(len(r["stuck"])))
        self.summary.Text = u"\n".join(lines)
        self.status_text.Text = (u"{0} move(s). Nothing changes in Revit until Apply.".format(n) if n
                                 else u"Nothing to move.")
        self.apply_btn.IsEnabled = n > 0 and not self.busy
        self._fill_moves()
        self._compute_numbers()

    # ---------------------------------------------------------------- room and door numbers
    def _num_changed(self, sender, e):
        self._compute_numbers()
        self._draw()

    def _compute_numbers(self):
        """numbering.plan for the view's level; fills the list (room -> number, door -> mark)."""
        from autodim import numbering_io as NIO
        self.num_list.Items.Clear()
        self.num_res = None
        n = self.nums
        if not n or not n["rooms"]:
            self.num_hint.Text = (u"Plans only: the rooms of the view's level, in its phase." if not n
                                  else u"No rooms on {0} in this phase.".format(n["level"]))
            self.num_btn.IsEnabled = False
            return
        try:
            base = int(self.num_base.Text.strip())
        except Exception:
            base = n["base"]
            self.num_base.Text = u"{0}".format(base)
        r = NIO.plan(n, renumber_rooms=self.num_mode.SelectedIndex == 0,
                     existing_doors=bool(self.num_existing.IsChecked), base=base)
        self.num_res = r
        rm = dict((x.id, x) for x in n["rooms"])
        dr = dict((x.id, x) for x in n["doors"])
        rows = []
        for i in sorted(r["rooms"], key=lambda i: int(r["rooms"][i]) if r["rooms"][i].isdigit() else 0):
            rows.append((("room", i), u"Room {0} {1}  \u2192  {2}".format(rm[i].number, rm[i].name, r["rooms"][i])))
        for i in sorted(r["doors"], key=lambda i: r["doors"][i]):
            rows.append((("door", i), u"Door {0}  \u2192  {1}".format(dr[i].mark or u"(no mark)", r["doors"][i])))
        for i, m in r["clash"]:
            rows.append((("door", i), u"Clash: {0} is already another door's mark".format(m)))
        for i, why in r["skipped"]:
            rows.append(((("room" if i in rm else "door"), i), u"Left as is ({0}): {1}".format(
                why, n["labels"].get(i, u""))))
        for key, text in rows:
            it = ListBoxItem()
            it.Content = text
            it.Tag = key
            self.num_list.Items.Add(it)
        st = [rm[i].name for i in r["street"]]
        kept = sum(1 for d in n["doors"] if not d.new and d.id not in r["doors"] and d.id in r["owner"])
        self.num_hint.Text = (u"{0}, phase {1}. Street: {2}. {3} room(s) and {4} door(s) to change{5}.".format(
            n["level"], n["phase"], u", ".join(st) or u"none (no doors between rooms)", len(r["rooms"]),
            len(r["doors"]), u"; {0} existing door(s) keep their marks".format(kept) if kept else u""))
        self.num_btn.IsEnabled = bool(r["rooms"] or r["doors"]) and not self.busy

    def _on_num_list(self, sender, e):
        it = self.num_list.SelectedItem
        if it is not None and it.Tag is not None:
            self._go_to(it.Tag, from_list=True)

    def _apply_numbers(self, sender, e):
        from autodim import numbering_io as NIO
        res = self.num_res
        if not res or not (res["rooms"] or res["doors"]):
            return

        def work(uidoc):
            doc = self._same_doc(uidoc)
            out = NIO.write(doc, res)
            view = doc.GetElement(self.view_id)
            return out, view, read_view(doc, view)

        def done(out):
            (nr, nd, failed), view, b = out
            self._take(view, b)
            self.picked = None
            self._compute()
            self._compute_numbers()
            self._draw()
            self.status_text.Text = (u"Numbered {0} room(s) and {1} door(s) (Ctrl+Z in Revit undoes it).{2}".format(
                nr, nd, u" Revit refused {0}.".format(len(failed)) if failed else u""))
        self._in_revit(u"Numbering in Revit...", work, done)

    def _fill_moves(self):
        """The moves list: what moves, then what has no clear spot (worth a look)."""
        r = self.res
        self.moves_list.Items.Clear()
        rows = []
        for k, m in enumerate(self.missing):
            rows.append((("missing", k), u"Untagged ({0}): ".format(m["rule"])))
        for i in r["annots"]:
            rows.append((("annot", i), u""))
        for k in r["texts"]:
            rows.append((("text", k), u""))
        for i in r["strings"]:
            rows.append((("string", i), u""))
        seen = set(k for k, _p in rows)
        for k in r["on_model"]:
            key = ("text", k) if ("text", k) in self.labels else ("annot", k)
            if key not in seen:
                rows.append((key, u"On a wall or fixture: "))
                seen.add(key)
        for k in r["stuck"]:
            key = ("text", k) if ("text", k) in self.labels else ("annot", k)
            if key not in seen:
                rows.append((key, u"No clear spot: "))
                seen.add(key)
        for key, pre in rows:
            it = ListBoxItem()
            it.Content = pre + self._name(key)
            it.Tag = key
            self.moves_list.Items.Add(it)

    def _name(self, key):
        if key[0] == "missing":
            m = self.missing[key[1]]
            return m["label"] + (u" (row of {0})".format(m["n"]) if m["n"] > 1 else u"")
        name = self.labels.get(key, u"{0} {1}".format(key[0], key[1]))
        if key[0] == "annot" and key[1] in self.hosts:
            name += u"  \u2192  " + self.labels.get(("host", self.hosts[key[1]][0]), u"")
        return name

    # ---------------------------------------------------------------- drawing
    def _legend(self):
        c = COLORS[self.dark]
        for key, text in (("model", u"Walls, fixtures, doors"), ("line_old", u"Before (where it is now)"),
                          ("line_new", u"Dimension line after"), ("text_ok", u"Dimension text after"),
                          ("text_model", u"Text on a wall or fixture"), ("text_bad", u"No clear spot"),
                          ("ann_new", u"Tag or note after"), ("host", u"Element a tag is on (line to its tag)"),
                          ("missing", u"Needs a tag (tag rules)"),
                          ("mark", u"Section / elevation marker (fixed)")):
            tb = TextBlock()
            tb.Text = u"■  " + text
            tb.Foreground = _brush(c[key])
            self.legend_panel.Children.Add(tb)

    def _bounds(self):
        xs, ys = [], []
        for s in self.data["strings"]:
            b = s.line_box()
            xs += [b[0], b[2]]
            ys += [b[1], b[3]]
        for a in self.data["annots"]:
            xs += [a.box[0], a.box[2]]
            ys += [a.box[1], a.box[3]]
        for m in self.missing:
            xs.append(m["pt"][0])
            ys.append(m["pt"][1])
        if not xs:
            return None
        return min(xs), min(ys), max(xs), max(ys)

    def _fit_and_draw(self):
        bb = self._bounds()
        w, h = self.host.ActualWidth, self.host.ActualHeight
        if bb is None or w <= 0 or h <= 0:
            return
        dx, dy = max(bb[2] - bb[0], 1.0), max(bb[3] - bb[1], 1.0)
        self.s = 0.92 * min(w / dx, h / dy)
        self.tx = (w - self.s * (bb[0] + bb[2])) / 2.0
        self.ty = (h + self.s * (bb[1] + bb[3])) / 2.0
        self._draw()

    def _p(self, x, y):
        return Point(self.s * x + self.tx, -self.s * y + self.ty)

    def _poly(self, pts, color, closed=True, thick=1.0, dash=False, fill=None):
        fig = PathFigure()
        fig.StartPoint = self._p(*pts[0])
        seg = PolyLineSegment()
        for q in pts[1:]:
            seg.Points.Add(self._p(*q))
        fig.Segments.Add(seg)
        fig.IsClosed = closed
        g = PathGeometry()
        g.Figures.Add(fig)
        p = Path()
        p.Data = g
        p.Stroke = _brush(color)
        p.StrokeThickness = thick
        if fill:
            p.Fill = _brush(fill)
        if dash:
            p.StrokeDashArray = DoubleCollection([3.0, 3.0])
        self.world.Children.Add(p)
        return p

    def _box(self, b, color, thick=1.0, dash=False, fill=None, tip=None):
        p = self._poly([(b[0], b[1]), (b[2], b[1]), (b[2], b[3]), (b[0], b[3])], color, True, thick, dash, fill)
        if tip:
            p.ToolTip = tip
            if not fill:
                p.Fill = _brush("#01000000")        # hit-testable inside, for the tooltip
        return p

    def _text(self, b, text, color):
        """The annotation's own text, sized to its box (skipped when too small to read)."""
        if not text:
            return
        wpx, hpx = (b[2] - b[0]) * self.s, (b[3] - b[1]) * self.s
        vert = hpx > 1.5 * wpx                     # vertical dimension text reads up the page
        long_, short = (hpx, wpx) if vert else (wpx, hpx)
        fs = min(short * 0.72, long_ / (0.56 * max(len(text), 1)), 22.0)
        if fs < 6:
            return
        tb = TextBlock()
        tb.Text = text
        tb.FontSize = fs
        tb.Foreground = _brush(color)
        tb.IsHitTestVisible = False
        lead = (short - fs * 1.3) / 2.0
        if vert:
            tb.RenderTransform = RotateTransform(-90)
            p = self._p(b[0], b[1])
            Canvas.SetLeft(tb, p.X + max(lead, 0))
            Canvas.SetTop(tb, p.Y - 1)
        else:
            p = self._p(b[0], b[3])
            Canvas.SetLeft(tb, p.X + 1)
            Canvas.SetTop(tb, p.Y + max(lead, 0))
        self.world.Children.Add(tb)

    def _label(self, pt, text, color, size, tip=None):
        """A short label centred on a model point (numbers)."""
        if not text:
            return
        tb = TextBlock()
        tb.Text = text
        tb.FontSize = size
        tb.FontWeight = FontWeights.SemiBold
        tb.Foreground = _brush(color)
        if tip:
            tb.ToolTip = tip
        q = self._p(pt[0], pt[1])
        Canvas.SetLeft(tb, q.X - 0.3 * size * len(text))
        Canvas.SetTop(tb, q.Y - 0.65 * size)
        self.world.Children.Add(tb)

    def _after_box(self, a):
        mv = self.res["annots"].get(a.id) if self.res else None
        b = a.box
        return (b[0] + mv[0], b[1] + mv[1], b[2] + mv[0], b[3] + mv[1]) if mv else b

    def _draw(self):
        if self.res is None:
            return
        c = COLORS[self.dark]
        self.world.Children.Clear()
        bb = self._bounds()
        for rid, loops in (self.data.get("loops") or {}).items():
            pick = self.picked == ("room", rid)
            for lp in loops or []:
                if len(lp) > 2:
                    p = self._poly(list(lp), c["host"] if pick else c["room"], True, 2.0 if pick else 1.0,
                                   fill=c["room_pick"] if pick else c["room_fill"])
                    p.ToolTip = self.labels.get(("room", rid), u"Room")
        drawn = [g["box"] for g in self.door_g if g["box"] is not None]
        for b in self.data["soft"]:
            if any(TD_same(b, d) for d in drawn):
                continue                                    # a door / window: drawn as itself below
            if bb is None or TF.overlap(b, (bb[0], bb[1], bb[2], bb[3])):
                self._box(b, c["model"], 0.6)
        for g in self.door_g:                               # doors and windows as Revit draws them
            if g["box"] is not None and bb is not None and not TF.overlap(g["box"], bb):
                continue
            for pts, closed in g["lines"]:
                if len(pts) >= 2:
                    self._poly(list(pts), c["door"], closed, 0.9)
        for b, k in self.data.get("marks") or ():          # section / elevation markers: fixed
            self._box(b, c["mark"], 1.4 if k == "head" else 0.8, dash=k == "line",
                      fill=c["mark_fill"] if k == "head" else None,
                      tip=u"Section / elevation marker: nothing goes on it")
        r = self.res
        stuck, on_model = set(r["stuck"]), set(r["on_model"])
        for s in self.data["strings"]:
            mv = r["strings"].get(s.id)
            ob = s.line_box()
            if mv:
                self._box(ob, c["line_old"], 1.0, dash=True)
                self._box((ob[0] + mv[0], ob[1] + mv[1], ob[2] + mv[0], ob[3] + mv[1]), c["line_new"], 1.6)
            else:
                self._box(ob, c["line_old"], 1.0)
            for t in s.texts:
                if t.key in r["texts"]:
                    self._box(t.box(), c["line_old"], 0.8, dash=True)
                    nb = t.box(r["texts"][t.key])
                    col = c["text_model"] if t.key in on_model else c["text_ok"]
                    self._box(nb, col, 1.4)
                elif mv:
                    self._box(t.box((t.c[0] + mv[0], t.c[1] + mv[1])), c["text_ok"], 1.0)
                else:
                    self._box(t.box(), c["text_bad"] if t.key in stuck else c["line_old"], 1.0)
        for a in self.data["annots"]:
            mv = r["annots"].get(a.id)
            if mv:
                self._box(a.box, c["ann_old"], 0.8, dash=True)
                nb = (a.box[0] + mv[0], a.box[1] + mv[1], a.box[2] + mv[0], a.box[3] + mv[1])
                self._box(nb, c["ann_new"], 1.6)
                ca = ((a.box[0] + a.box[2]) / 2.0, (a.box[1] + a.box[3]) / 2.0)
                self._poly([ca, (ca[0] + mv[0], ca[1] + mv[1])], c["arrow"], closed=False, thick=1.0)
            else:
                self._box(a.box, c["text_bad"] if a.id in stuck else c["ann_old"], 1.0)
        # what each tag is on: a line from the tag to it, its outline when it is an element-sized thing (not a
        # whole wall or room) or the clicked tag's, the tag's text, and a tooltip
        drawn = set()
        big = 8.0 * self.view.Scale / 48.0          # 2" on paper
        for a in self.data["annots"]:
            nb = self._after_box(a)
            h = self.hosts.get(a.id)
            tip = self._name(("annot", a.id))
            if h is not None and h[1] is not None:
                eb = h[1]
                small = max(eb[2] - eb[0], eb[3] - eb[1]) <= big
                is_pick = self.picked is not None and self.picked[0] == "annot" and                     self.hosts.get(self.picked[1], (None,))[0] == h[0]
                if (small or is_pick) and h[0] not in drawn:
                    drawn.add(h[0])
                    self._box(eb, c["host"], 2.0 if is_pick else 1.0, tip=self.labels.get(("host", h[0]), u""))
                ca = ((nb[0] + nb[2]) / 2.0, (nb[1] + nb[3]) / 2.0)
                ce = (min(max(ca[0], eb[0]), eb[2]), min(max(ca[1], eb[1]), eb[3]))     # nearest point on it
                if ce == ca:
                    ce = ((eb[0] + eb[2]) / 2.0, (eb[1] + eb[3]) / 2.0)
                self._poly([ca, ce], c["link"], closed=False, thick=0.8, dash=True)
            self._box(nb, c["ann_new"] if a.id in r["annots"] else c["ann_old"], 0.1, tip=tip)
            self._text(nb, self.labels.get(("raw", a.id), u""), c["label"])
        for s in self.data["strings"]:
            mv = r["strings"].get(s.id)
            for t in s.texts:
                if t.key in r["texts"]:
                    tb = t.box(r["texts"][t.key])
                elif mv:
                    tb = t.box((t.c[0] + mv[0], t.c[1] + mv[1]))
                else:
                    tb = t.box()
                self._text(tb, self.labels.get(("raw", t.key), u""), c["label"])
        # room and door numbers after (numbering)
        nr = self.num_res
        if nr and self.nums:
            for x in self.nums["rooms"]:
                v = nr["numbers"].get(x.id, x.number)
                col = c["line_new"] if x.id in nr["rooms"] else c["label"]
                self._label(x.c, v, col, 13, u"Room {0} {1}".format(x.number, x.name))
            for d in self.nums["doors"]:
                if d.id in nr["doors"]:
                    self._label(d.pt, nr["doors"][d.id], c["ann_new"], 10, u"Door " + (d.mark or u"(no mark)"))
                elif d.id in nr["owner"]:
                    self._label(d.pt, d.mark, c["ann_old"], 9, u"Door " + (d.mark or u"(no mark)"))
        # elements that still need a tag
        for k, m in enumerate(self.missing):
            q = self._p(*m["pt"])
            dot = Ellipse()
            dot.Width = dot.Height = 12
            dot.Stroke = _brush(c["missing"])
            dot.StrokeThickness = 2
            dot.Fill = _brush("#33DC2626")
            dot.ToolTip = u"Needs a tag ({0}): {1}".format(m["rule"], self._name(("missing", k)))
            Canvas.SetLeft(dot, q.X - 6)
            Canvas.SetTop(dot, q.Y - 6)
            self.world.Children.Add(dot)
        # strings picked for Align: the first heavier
        for k, sid in enumerate(getattr(self, "multi", [])):
            st = [x for x in self.data["strings"] if x.id == sid]
            if st:
                self._box(st[0].line_box(), c["host"], 3.0 if k == 0 else 2.0)
        # the item clicked, and the one being dragged (where it will land)
        for key, col, off in ((self.picked, c["line_new"], (0.0, 0.0)),
                              (self.drag_key if self.drag_key and self.drag_key[0] != "pan" else None,
                               c["arrow"], self.drag_off)):
            if key is None:
                continue
            b0, b1 = self._boxes(key)
            b = b1 or b0
            if b is not None:
                self._box((b[0] + off[0], b[1] + off[1], b[2] + off[0], b[3] + off[1]), col, 2.4)

    def _wheel(self, sender, e):
        p = e.GetPosition(self.host)
        k = 1.2 if e.Delta > 0 else 1.0 / 1.2
        self.tx = p.X - k * (p.X - self.tx)
        self.ty = p.Y - k * (p.Y - self.ty)
        self.s *= k
        self._draw()

    def _down(self, sender, e):
        p = e.GetPosition(self.host)
        self.down_at = (p, self._hit(p.X, p.Y))
        self.drag = p
        self.drag_key, self.drag_off = None, (0.0, 0.0)
        self.host.CaptureMouse()

    def _move(self, sender, e):
        if self.drag is None or self.down_at is None:
            return
        p = e.GetPosition(self.host)
        p0, key = self.down_at
        if self.drag_key is None and abs(p.X - p0.X) + abs(p.Y - p0.Y) < 4:
            return                      # not a drag yet: may still be a click
        if key is not None and key[0] not in ("room", "missing") and not self.busy:
            self.drag_key = key         # an item: drag it (a room or an untagged element pans)
            self.drag_off = ((p.X - p0.X) / self.s, -(p.Y - p0.Y) / self.s)
            self._draw()
            return
        self.drag_key = ("pan",)        # empty canvas: pan
        self.tx += p.X - self.drag.X
        self.ty += p.Y - self.drag.Y
        self.drag = p
        self._draw()

    def _up(self, sender, e):
        self.host.ReleaseMouseCapture()
        down, key, off = self.down_at, self.drag_key, self.drag_off
        self.drag, self.down_at, self.drag_key, self.drag_off = None, None, None, (0.0, 0.0)
        if down is None:
            return
        if key is None:                 # a click
            k = down[1]
            if k is not None and (Keyboard.Modifiers & ModifierKeys.Control) == ModifierKeys.Control and                     k[0] in ("string", "text"):
                self._toggle_multi(k[1] if k[0] == "string" else k[1][0])
                return
            if k is not None:
                self._go_to(k)
            return
        if key[0] in ("missing", "room"):
            self._go_to(key)
        elif key[0] != "pan":
            self._drop(key, off)

    # ---------------------------------------------------------------- align
    def _toggle_multi(self, sid):
        if sid in self.multi:
            self.multi.remove(sid)
        else:
            self.multi.append(sid)
        n = len(self.multi)
        self.align_btn.IsEnabled = n >= 2 and not self.busy
        self.align_btn.Content = u"Align strings ({0})".format(n) if n else u"Align strings"
        if n:
            _mv, why = TD.align(self.data["strings"], self.multi)
            self.align_hint.Text = (why if (why and n >= 2) else
                                    u"{0} picked; the first is the line the others join.".format(n))
        else:
            self.align_hint.Text = u"Ctrl+click dimension strings on the preview (the first is the line the "                                    u"others join), then Align."
        self._draw()

    def _align(self, sender, e):
        moves, why = TD.align(self.data["strings"], self.multi)
        if why:
            self.align_hint.Text = why
            return
        ids = list(self.multi)
        one = {"strings": moves, "texts": {}, "annots": {}, "leader": {}}
        data = self.data

        def work(uidoc):
            doc = self._same_doc(uidoc)
            if moves:
                TI.write(doc, data, one, self.opts, name=u"ODI Clean Up: align dimensions")
            view = doc.GetElement(self.view_id)
            return view, read_view(doc, view)

        def done(out):
            view, b = out
            for i in ids:                       # lined up by hand: spacing leaves them on that line
                self.fixed.add(("string", i))
            self._take(view, b)
            self.multi = []
            self.align_btn.IsEnabled = False
            self.align_btn.Content = u"Align strings"
            self.align_hint.Text = u"Lined up {0} string(s) (Ctrl+Z in Revit undoes it). Clean Up keeps them "                                    u"on that line.".format(len(ids))
            self._compute()
            self._draw()
        self._in_revit(u"Aligning in Revit...", work, done)

    # ---------------------------------------------------------------- moving by hand
    def _mark_fixed(self, data):
        """Items placed by hand stay put: tags and notes, strings, a string's texts."""
        for a in data["annots"]:
            if ("annot", a.id) in self.fixed:
                a.movable = False
        for st in data["strings"]:
            if ("string", st.id) in self.fixed:
                st.movable = False
            if ("texts", st.id) in self.fixed:
                st.texts_fixed = True

    # ---------------------------------------------------------------- nudge with the arrow keys
    NUDGE_IN, NUDGE_BIG_IN = 1.0 / 16.0, 0.25          # on paper; Shift: the big step

    def _on_key(self, sender, e):
        """Arrow keys nudge the picked dimension string, dimension text, tag or note (1/16 in on paper, Shift
        1/4 in). Presses add up and go to Revit once they stop, as one undo."""
        from System.Windows.Input import Key, Keyboard, ModifierKeys
        from System.Windows.Controls import ComboBox, TextBox
        steps = {Key.Left: (-1, 0), Key.Right: (1, 0), Key.Up: (0, 1), Key.Down: (0, -1)}
        if e.Key not in steps or self.picked is None or self.picked[0] not in ("annot", "string", "text"):
            return
        if isinstance(Keyboard.FocusedElement, (ComboBox, TextBox)):
            return
        e.Handled = True
        big = (Keyboard.Modifiers & ModifierKeys.Shift) == ModifierKeys.Shift
        step = (self.NUDGE_BIG_IN if big else self.NUDGE_IN) / 12.0 * self.view.Scale
        dx, dy = steps[e.Key]
        key = self.picked
        if self._nudge is not None and self._nudge[0] != key:
            self._flush_nudge()
        off = self._nudge[1] if self._nudge else (0.0, 0.0)
        self._nudge = (key, (off[0] + dx * step, off[1] + dy * step))
        o = self._nudge[1]
        self.status_text.Text = u"Nudge {0}: {1:+.3f} in across, {2:+.3f} in up on paper (goes to Revit when you "             u"stop).".format(self.labels.get(key, u""), o[0] / self.view.Scale * 12.0, o[1] / self.view.Scale * 12.0)
        if self._nudge_timer is None:
            from System.Windows.Threading import DispatcherTimer
            from System import TimeSpan
            self._nudge_timer = DispatcherTimer()
            self._nudge_timer.Interval = TimeSpan.FromMilliseconds(600)
            self._nudge_timer.Tick += self._on_nudge_tick
        self._nudge_timer.Stop()
        self._nudge_timer.Start()

    def _on_nudge_tick(self, sender, e):
        self._flush_nudge()

    def _flush_nudge(self):
        if self._nudge_timer is not None:
            self._nudge_timer.Stop()
        if self._nudge is None:
            return
        if self.busy:                                   # Revit is still on the last one: shortly
            self._nudge_timer.Start()
            return
        key, off = self._nudge
        self._nudge = None
        if abs(off[0]) + abs(off[1]) > 1e-9:
            self._drop(key, off)

    def _drop(self, key, off):
        """Move the dragged item in Revit: from where the preview shows it (after Clean Up's plan) by the drag."""
        r, data = self.res, self.data
        one = {"strings": {}, "texts": {}, "annots": {}, "leader": {}}
        kind = key[0]
        if kind == "annot":
            a = [x for x in data["annots"] if x.id == key[1]]
            if not a or not a[0].movable and ("annot", key[1]) not in self.fixed:
                self.status_text.Text = u"That one is pinned in Revit - unpin it to move it."
                self._draw()
                return
            mv = r["annots"].get(key[1], (0.0, 0.0))
            one["annots"][key[1]] = (mv[0] + off[0], mv[1] + off[1])
            one["leader"][key[1]] = bool(a[0].leader)
            fix = ("annot", key[1])
        elif kind == "string":
            st = [x for x in data["strings"] if x.id == key[1]][0]
            if not st.movable and ("string", st.id) not in self.fixed:
                self.status_text.Text = u"That string is pinned in Revit - unpin it to move it."
                self._draw()
                return
            k = off[0] * st.n[0] + off[1] * st.n[1]          # a string moves across itself only
            mv = r["strings"].get(st.id, (0.0, 0.0))
            one["strings"][st.id] = (mv[0] + k * st.n[0], mv[1] + k * st.n[1])
            fix = ("string", st.id)
        else:
            st = [x for x in data["strings"] if any(t.key == key[1] for t in x.texts)][0]
            t = [x for x in st.texts if x.key == key[1]][0]
            if getattr(st, "texts_fixed", False) and ("texts", st.id) not in self.fixed:
                self.status_text.Text = u"Revit does not let this dimension's text move."
                self._draw()
                return
            mv = r["strings"].get(st.id, (0.0, 0.0))
            c = r["texts"].get(t.key, (t.c[0] + mv[0], t.c[1] + mv[1]))
            if st.id in r["strings"]:
                one["strings"][st.id] = mv            # its string's planned move comes along
            one["texts"][t.key] = (c[0] + off[0], c[1] + off[1])
            fix = ("texts", st.id)
        name = self.labels.get(key, u"")

        def work(uidoc):
            doc = self._same_doc(uidoc)
            TI.write(doc, data, one, self.opts, name=u"ODI Clean Up: move by hand")
            view = doc.GetElement(self.view_id)
            return view, read_view(doc, view)

        def done(out):
            view, b = out
            self.fixed.add(fix)
            self._take(view, b)
            self.picked = key
            self._compute()
            self._draw()
            self.status_text.Text = (u"Moved " + name + u" in Revit (Ctrl+Z undoes it). Clean Up leaves it there. "
                                     u"{0} other move(s) still to Apply.".format(self._n_moves()))
        self._in_revit(u"Moving it in Revit...", work, done)

    # ---------------------------------------------------------------- find, zoom, select
    def _boxes(self, key):
        """(box now, box after) of an item in model feet."""
        r, kind = self.res, key[0]
        if kind == "room":
            pts = [q for lp in (self.data.get("loops") or {}).get(key[1], []) for q in lp]
            if not pts:
                return None, None
            return (min(q[0] for q in pts), min(q[1] for q in pts), max(q[0] for q in pts),
                    max(q[1] for q in pts)), None
        if kind == "door":
            d = [x for x in ((self.nums or {}).get("doors") or []) if x.id == key[1]]
            if not d:
                return None, None
            q, h = d[0].pt, max(d[0].width, 3.0) / 2.0 + 1.0
            return (q[0] - h, q[1] - h, q[0] + h, q[1] + h), None
        if kind == "missing":
            m = self.missing[key[1]]
            if m.get("box"):
                return m["box"], None
            d = 6.0 / max(self.s, 1e-6)
            return (m["pt"][0] - d, m["pt"][1] - d, m["pt"][0] + d, m["pt"][1] + d), None
        if kind == "annot":
            a = [x for x in self.data["annots"] if x.id == key[1]]
            if not a:
                return None, None
            b, mv = a[0].box, r["annots"].get(key[1])
            return b, ((b[0] + mv[0], b[1] + mv[1], b[2] + mv[0], b[3] + mv[1]) if mv else None)
        for st in self.data["strings"]:
            mv = r["strings"].get(st.id)
            if kind == "string" and st.id == key[1]:
                b = st.line_box()
                return b, ((b[0] + mv[0], b[1] + mv[1], b[2] + mv[0], b[3] + mv[1]) if mv else None)
            if kind == "text":
                for t in st.texts:
                    if t.key == key[1]:
                        if t.key in r["texts"]:
                            return t.box(), t.box(r["texts"][t.key])
                        if mv:
                            return t.box(), t.box((t.c[0] + mv[0], t.c[1] + mv[1]))
                        return t.box(), None
        return None, None

    def _element_ids(self, key):
        """What to select in Revit: a tag with the element it tags (a TYP. note with its tag's element), a
        dimension text's dimension, an untagged element."""
        if key[0] == "missing":
            return [self.missing[key[1]]["eid"]]
        if key[0] in ("room", "door"):
            return [key[1]]
        if key[0] == "text":
            return [key[1][0]]
        ids = [key[1]]
        h = self.hosts.get(key[1]) if key[0] == "annot" else None
        if h is not None and h[0] not in ids:
            ids.append(h[0])
        return ids

    def _hit(self, px, py):
        """The item under a click on the preview: tags and notes first, then dimension text, then strings."""
        x, y = (px - self.tx) / self.s, (self.ty - py) / self.s
        pad = 4.0 / self.s
        best = None
        keys = [("missing", k) for k in range(len(self.missing))]
        keys += [("annot", a.id) for a in self.data["annots"]]
        keys += [("text", t.key) for st in self.data["strings"] for t in st.texts]
        keys += [("string", st.id) for st in self.data["strings"]]
        for rank, key in enumerate(keys):
            for b in self._boxes(key):
                if b is None:
                    continue
                if b[0] - pad <= x <= b[2] + pad and b[1] - pad <= y <= b[3] + pad:
                    area = (b[2] - b[0]) * (b[3] - b[1])
                    order = {"missing": 0, "annot": 0, "text": 1}.get(key[0], 2)
                    if best is None or (order, area) < best[0]:
                        best = ((order, area), key)
        if best is None:                        # inside a room: the room
            from autodim import placer as PLC
            for rid, loops in (self.data.get("loops") or {}).items():
                if loops and PLC.in_room((x, y), loops):
                    return ("room", rid)
        return best[1] if best else None

    def _on_list(self, sender, e):
        it = self.moves_list.SelectedItem
        if it is not None and it.Tag is not None:
            self._go_to(it.Tag, from_list=True)

    def _go_to(self, key, from_list=False):
        """Highlight the item and zoom Revit to it (where it is and where it goes), selecting it - a tag with the
        element it tags. The preview stays as it is. On a sheet that shows the view, the sheet zooms."""
        b0, b1 = self._boxes(key)
        if b0 is None:
            return
        bs = [b for b in (b0, b1) if b is not None]
        box = (min(b[0] for b in bs), min(b[1] for b in bs), max(b[2] for b in bs), max(b[3] for b in bs))
        self.picked = key
        if not from_list:
            for it in self.moves_list.Items:
                if it.Tag == key:
                    self.moves_list.SelectionChanged -= self._on_list
                    self.moves_list.SelectedItem = it
                    self.moves_list.ScrollIntoView(it)
                    self.moves_list.SelectionChanged += self._on_list
                    break
        self._draw()
        ids = self._element_ids(key)
        if key[0] == "annot" and key[1] in self.hosts and self.hosts[key[1]][1] is not None:
            eb = self.hosts[key[1]][1]                  # the tag and its element both in the zoom
            box = (min(box[0], eb[0]), min(box[1], eb[1]), max(box[2], eb[2]), max(box[3], eb[3]))
        x0, y0, x1, y1 = zoom_box(self.view, box)
        name = self._name(key)

        def work(uidoc):
            from System.Collections.Generic import List
            from Autodesk.Revit.DB import ElementId, XYZ, ViewType
            from autodim import revit_io as IO
            doc = self._same_doc(uidoc)
            lst = List[ElementId]([IO.to_id(i) for i in ids])
            where = zoom_to(uidoc, doc.GetElement(self.view_id), (x0, y0, x1, y1))
            if where is None and lst.Count:
                uidoc.ShowElements(lst)                 # the view would not open here: Revit's own zoom
            try:
                uidoc.Selection.SetElementIds(lst)
                picked = True
            except Exception:
                picked = False
            return where == "sheet", picked

        def done(out):
            on_sheet, picked = out
            self._done_status(u"Zoomed to " + name + (u" on the sheet" if on_sheet else u"") +
                              (u" (selected in Revit)." if picked else u".") +
                              (u" Arrow keys nudge it (Shift: bigger steps)." if key[0] in ("annot", "string", "text")
                               else u""))
        self._in_revit(u"Zooming to it in Revit...", work, done)

    def _done_status(self, text):
        self.status_text.Text = text
        self.apply_btn.IsEnabled = bool(self.res and self._n_moves())

    # ---------------------------------------------------------------- apply, refresh
    def _apply(self, sender, e):
        res, opts, data = self.res, dict(self.opts), self.data
        only = data.get("only")

        def work(uidoc):
            doc = self._same_doc(uidoc)
            n = TI.write(doc, data, res, opts)
            view = doc.GetElement(self.view_id)
            return n, view, read_view(doc, view)

        def done(out):
            n, view, b = out
            self._take(view, b)
            self.picked = None
            self._titles()
            self._compute()
            self._draw()
            self.status_text.Text = (u"Applied: {0} string(s), {1} dimension text(s), {2} tag(s) / note(s) moved; "
                                     u"{3} leader(s) added. Ctrl+Z in Revit undoes it. Still to move: {4}.".format(
                                         n["strings"], n["texts"], n["annots"], n["leaders"], self._n_moves()))
        self._in_revit(u"Applying in Revit...", work, done)

    def _refresh(self, sender, e, ask=True):
        def work(uidoc):
            doc = uidoc.Document
            view, why = resolve_view(uidoc, ask)
            if view is None:
                return why
            sel = [i.Value for i in uidoc.Selection.GetElementIds()]
            return doc, view, read_view(doc, view), sel

        def done(out):
            if not isinstance(out, tuple):
                self._done_status(out)
                return
            doc, view, b, sel = out
            if doc.Title != self.doc_title or view.Id != self.view_id:
                self.fixed = set()
            self.doc, self.selection = doc, sel
            self.view_id, self.doc_title = view.Id, doc.Title
            self._take(view, b)
            self.picked = None
            self.only_sel.IsEnabled = bool(sel)
            self.only_sel.IsChecked = bool(sel) and bool(self.only_sel.IsChecked)
            self._titles()
            self._compute()
            self._fit_and_draw()
        self._in_revit(u"Reading the view...", work, done)

    def _on_view_activated(self, sender, args):
        """Follow the active view: read it when it is another view (on a sheet, the selected or only viewport)."""
        if self.closing:
            return

        def go():
            if self.closing or self.busy:
                return
            try:
                uidoc = _ui_doc()
                act = uidoc.ActiveView if uidoc is not None else None
                if act is not None and act.Id == self.view_id and uidoc.Document.Title == self.doc_title:
                    return
            except Exception:
                pass
            self._refresh(None, None, ask=False)
        self._ui(go)

    def _add_tags(self, sender, e):
        """Tag what the tag rules say is untagged (as Auto Dimension's Tags tab), then read the view again."""
        disc, keys = self.disc, list(self.tag_rules)
        if not disc or not keys:
            return

        def work(uidoc):
            from autodim import tags_io as TGI
            doc = self._same_doc(uidoc)
            view = doc.GetElement(self.view_id)
            lines = TGI.apply(doc, view, disc, keys)
            return lines, view, read_view(doc, view)

        def done(out):
            lines, view, b = out
            self._take(view, b)
            self.picked = None
            self._titles()
            self._compute()
            self._draw()
            self.status_text.Text = u" ".join(lines[:3]) + u" Ctrl+Z in Revit undoes it."
        self._in_revit(u"Adding the missing tags...", work, done)


def show():
    if forms.activate_open_window(ENVVAR_KEY):
        return
    doc = revit.doc
    view, why = resolve_view(revit.uidoc, ask=True)
    if view is None:
        forms.alert(why)
        return
    sel = [i.Value for i in revit.uidoc.Selection.GetElementIds()]
    b = read_view(doc, view)
    data = b["data"]
    if not data["strings"] and not data["annots"] and not b["missing"]:
        forms.alert(u"No dimensions, tags or text notes in {0}.".format(view.Name))
        return
    w = CleanupWindow(doc, view, b, sel)
    script.set_envvar(ENVVAR_KEY, w)
    w.show(modal=False)
