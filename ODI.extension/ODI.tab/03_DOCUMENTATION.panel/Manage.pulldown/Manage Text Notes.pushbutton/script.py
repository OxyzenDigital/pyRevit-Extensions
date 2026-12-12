# -*- coding: utf-8 -*-
__title__ = "Manage Text Notes"
__author__ = "Oxyzen Digital Inc"

import os
from pyrevit import forms, revit
from System.Collections.Generic import List
import clr
clr.AddReference("PresentationCore")
clr.AddReference("PresentationFramework")
clr.AddReference("WindowsBase")
from System.Windows.Controls import TextBlock
from odishared.ui import theme
from view_model import ManageTextNotesViewModel

doc = revit.doc
uidoc = revit.uidoc

class ManageTextNotesWindow(forms.WPFWindow):
    def __init__(self, xaml_file_name):
        forms.WPFWindow.__init__(self, xaml_file_name)
        
        theme.apply(self)
        self.vm = ManageTextNotesViewModel()
        self.DataContext = self.vm
        self.vm.StatusCallback = self.colour_status
        self.colour_status(self.vm.StatusSev)

        # Window buttons
        self.Btn_Close.Click += self.close_window
        self.Btn_Replace.Click += self.replace_selected

        # Main Toolbar
        self.Btn_ScanActive.Click += self.scan_active
        self.Btn_ScanProject.Click += self.scan_project

        # Tree Footer
        self.Btn_ExpandAll.Click += self.expand_all
        self.Btn_CollapseAll.Click += self.collapse_all
        self.Btn_SelectAll.Click += self.select_all
        self.Btn_SelectNone.Click += self.select_none
        # Notes Grid Toolbar
        self.Btn_ExportNew.Click += self.export_new
        self.Btn_AppendProject.Click += self.append_project

        # Master DB Editor Toolbar
        self.Btn_ClearCanvas.Click += self.clear_canvas
        self.Btn_PickFile.Click += self.pick_file
        self.Btn_SaveFile.Click += self.save_file
        self.Btn_SaveAsFile.Click += self.save_as_file
        self.Btn_AddNote.Click += self.add_note
        
        self.Btn_MasterExpandAll.Click += self.master_expand_all
        self.Btn_MasterCollapseAll.Click += self.master_collapse_all

        # Tree Events
        self.systemTree.SelectedItemChanged += self.tree_selection_changed
        self.systemTree.MouseDoubleClick += self.tree_double_click
        self.Tree_Master.MouseDoubleClick += self.tree_master_double_click

        # Grid Events
        self.Grid_Notes.MouseDoubleClick += self.grid_double_click
        self.Grid_Notes.SelectionChanged += self.grid_selection_changed

        self.setup_grid_context_menu()
        self.setup_tree_context_menu()
        self.setup_master_tree_context_menu()
        
        self.vm.ActionCallback = self.update_action_buttons
        self.update_action_buttons()

    def colour_status(self, sev):
        """The status line in the colour of its severity ("fail" | "warn" | "ok" | "info"), or plain (None)."""
        try:
            if sev:
                self.txtStatus.Foreground = theme.sev_brush(sev, theme.is_dark(self))
            else:
                self.txtStatus.ClearValue(TextBlock.ForegroundProperty)
        except Exception:
            pass

    # --- UI Events ---

    def close_window(self, sender, args):
        self.Close()

    def export_new(self, sender, args):
        checked_notes = [n for n in self.vm.CurrentNotes if n.IsChecked]
        selected_notes = list(dict.fromkeys(checked_notes + list(self.Grid_Notes.SelectedItems)))
        if not selected_notes:
            selected_notes = self.vm.get_notes_from_checked_sheets()
        if not selected_notes:
            self.vm.report("Select notes in the middle list, or check sheets, first.", "warn")
            return
        self.vm.export_selected_to_new_file(selected_notes)
        self.clear_grid_selection()

    def BtnAppendSingleNote_Click(self, sender, args):
        try:
            note_item = sender.DataContext
            if note_item:
                self.vm.append_project_notes_to_master([note_item])
                self.clear_grid_selection()
        except Exception: pass

    def clear_canvas(self, sender, args):
        try:
            if len(self.vm.MasterNotes) > 0:
                res = forms.alert("Take all {} notes out of the list?\n\n"
                                  "The notes file itself changes only when you save.".format(len(self.vm.MasterNotes)),
                                  title="Manage Text Notes", yes=True, no=True)
                if not res: return
            self.vm.MasterNotes = []
            self.vm.filter_master_notes()
            self.vm.StatusText = "The notes file list is empty."
            self.update_action_buttons()
        except Exception: pass

    def pick_file(self, sender, args):
        self.vm.pick_file()

    def save_file(self, sender, args):
        self.vm.save_master_file()

    def save_as_file(self, sender, args):
        self.vm.save_master_file(save_as=True)

    def add_note(self, sender, args):
        self.vm.add_new_master_note()

    def master_expand_all(self, sender, args):
        self.vm.expand_all_master(True)

    def master_collapse_all(self, sender, args):
        self.vm.expand_all_master(False)

    def Tree_Master_SelectedItemChanged(self, sender, args):
        self.vm.SelectedMasterNote = args.NewValue
        self.update_action_buttons()
    def BtnReplaceNotes_Click(self, sender, args):
        try:
            master_note = sender.DataContext
            if not master_note: return
            self.vm.SelectedMasterNote = master_note
            
            checked_notes = [n for n in self.vm.CurrentNotes if n.IsChecked]
            selected_notes = list(dict.fromkeys(checked_notes + list(self.Grid_Notes.SelectedItems)))
            if not selected_notes: return
            
            if len(selected_notes) > 1:
                res = forms.alert("Replace {} notes on the sheets with this note?".format(len(selected_notes)),
                                  title="Manage Text Notes", yes=True, no=True)
                if not res: return
                
            self.vm.replace_selected_project_notes(selected_notes)
            self.clear_grid_selection()
        except Exception as e:
            self.vm.report("The notes were not replaced: {}".format(e), "fail")

    def BtnEditNote_Click(self, sender, args):
        try:
            master_note = sender.DataContext
            if not master_note: return
            self.begin_editing_master_note(master_note)
        except Exception: pass

    def BtnAddNoteBelow_Click(self, sender, args):
        try:
            master_note = sender.DataContext
            if not master_note: return
            self.vm.add_note_below(master_note)
        except: pass

    def BtnDeleteNote_Click(self, sender, args):
        try:
            master_note = sender.DataContext
            if not master_note: return
            self.vm.delete_specific_master_note(master_note)
        except: pass

    def BtnDoneEdit_Click(self, sender, args):
        try:
            note = sender.DataContext
            note.IsEditing = False
        except Exception: pass

    def BtnCaseUpper_Click(self, sender, args):
        try:
            note = sender.DataContext
            if note and note.Text: note.Text = note.Text.upper()
        except Exception: pass

    def BtnCaseLower_Click(self, sender, args):
        try:
            note = sender.DataContext
            if note and note.Text: note.Text = note.Text.lower()
        except Exception: pass

    def BtnCaseTitle_Click(self, sender, args):
        try:
            note = sender.DataContext
            if note and note.Text: note.Text = note.Text.title()
        except Exception: pass

    def scan_project(self, sender, args):
        self.vm.scan_project()
        
    def scan_active(self, sender, args):
        self.vm.scan_active()
        self.update_action_buttons()

    def expand_all(self, sender, args):
        self.vm.expand_all_sheets(True)

    def collapse_all(self, sender, args):
        self.vm.expand_all_sheets(False)

    def select_all(self, sender, args):
        self.vm.select_all_sheets(True)

    # --- UI Events ---

    def begin_editing_master_note(self, master_note):
        try:
            self.vm.SelectedMasterNote = master_note
            master_note.IsEditing = True
            
            self.clear_grid_selection()
            
            match_text = master_note.Text
            found_match = False
            for n in self.vm.CurrentNotes:
                if n.Text == match_text:
                    n.IsChecked = True
                    found_match = True
            if found_match:
                self.Grid_Notes.Items.Refresh()
                self.update_action_buttons()
        except Exception: pass

    def clear_grid_selection(self):
        try:
            for n in self.vm.CurrentNotes:
                n.IsChecked = False
            self.Grid_Notes.SelectedItems.Clear()
            self.Grid_Notes.Items.Refresh()
            self.update_action_buttons()
        except Exception: pass

    def update_action_buttons(self):
        checked_notes = [n for n in self.vm.CurrentNotes if n.IsChecked]
        has_grid_target = len(self.Grid_Notes.SelectedItems) > 0 or len(checked_notes) > 0
        
        has_master_note = self.vm.SelectedMasterNote is not None
        
        has_checked_sheets = False
        def check_sheets(nodes):
            for n in nodes:
                if getattr(n, 'NodeType', '') == "Sheet" and n.IsChecked:
                    return True
                if hasattr(n, 'Children') and n.Children:
                    if check_sheets(n.Children): return True
            return False
        if self.vm.Sheets:
            has_checked_sheets = check_sheets(self.vm.Sheets)
            
        self.Btn_ExportNew.IsEnabled = has_grid_target or has_checked_sheets
        self.Btn_AppendProject.IsEnabled = has_grid_target or has_checked_sheets
        # We also need to update the VM's property for RelativeSource bindings
        self.vm.CanReplaceSelected = has_grid_target
        self.vm.CanReplaceAll = has_checked_sheets
        try:
            self.Btn_Replace.IsEnabled = has_grid_target and has_master_note
        except Exception:
            pass
        
        self.Btn_SaveFile.IsEnabled = len(self.vm.MasterNotes) > 0
        self.Btn_SaveAsFile.IsEnabled = len(self.vm.MasterNotes) > 0

    def tree_selection_changed(self, sender, args):
        self.vm.update_selected_sheet(args.NewValue)
        self.update_action_buttons()

    def grid_selection_changed(self, sender, args):
        self.update_action_buttons()

    def select_none(self, sender, args):
        self.vm.select_all_sheets(False)

    # --- Actions ---

    def append_project(self, sender, args):
        checked_notes = [n for n in self.vm.CurrentNotes if n.IsChecked]
        selected_notes = list(dict.fromkeys(checked_notes + list(self.Grid_Notes.SelectedItems)))
        if not selected_notes:
            selected_notes = self.vm.get_notes_from_checked_sheets()
        if not selected_notes: return
        self.vm.append_project_notes_to_master(selected_notes)
        self.clear_grid_selection()

    def replace_selected(self, sender, args):
        try:
            master_note = self.vm.SelectedMasterNote
            if not master_note:
                self.vm.report("Select the note to use in the notes file on the right first.", "warn")
                return
                
            checked_notes = [n for n in self.vm.CurrentNotes if n.IsChecked]
            selected_notes = list(dict.fromkeys(checked_notes + list(self.Grid_Notes.SelectedItems)))
            if not selected_notes:
                self.vm.report("Select the notes to replace in the middle list first.", "warn")
                return
            
            if len(selected_notes) > 1:
                res = forms.alert("Replace {} notes on the sheets with this note?".format(len(selected_notes)),
                                  title="Manage Text Notes", yes=True, no=True)
                if not res: return
                
            self.vm.replace_selected_project_notes(selected_notes)
            self.clear_grid_selection()
        except Exception as e:
            self.vm.report("The notes were not replaced: {}".format(e), "fail")

    # --- Navigation ---

    def tree_selection_changed(self, sender, args):
        try:
            selected_node = self.systemTree.SelectedItem
            self.vm.update_selected_sheet(selected_node)
        except Exception: pass

    def tree_double_click(self, sender, args):
        try:
            selected_node = self.systemTree.SelectedItem
            if selected_node and hasattr(selected_node, "Sheet"):
                if doc.ActiveView.Id != selected_node.Sheet.Id:
                    uidoc.ActiveView = selected_node.Sheet
                elem_ids = List[revit.DB.ElementId]([selected_node.Sheet.Id])
                uidoc.ShowElements(elem_ids)
                uidoc.Selection.SetElementIds(elem_ids)
        except Exception: pass

    def grid_selection_changed(self, sender, args):
        try:
            if getattr(self.Cb_AutoZoom, "IsChecked", False):
                selected_note = self.Grid_Notes.SelectedItem
                if selected_note:
                    self.vm.zoom_to_note(selected_note)
        except Exception: pass

    def grid_double_click(self, sender, args):
        try:
            selected_note = self.Grid_Notes.SelectedItem
            if selected_note:
                self.ctx_select_parent(sender, args)
                self.vm.zoom_to_note(selected_note)
        except Exception: pass

    def tree_master_double_click(self, sender, args):
        try:
            selected_node = self.Tree_Master.SelectedItem
            if selected_node and selected_node.NodeType == "MasterNote":
                self.begin_editing_master_note(selected_node)
        except Exception: pass

    # --- Context Menus ---

    def setup_tree_context_menu(self):
        from System.Windows.Controls import ContextMenu, MenuItem
        ctx_menu = ContextMenu()
        
        item_zoom = MenuItem()
        item_zoom.Header = "Zoom to sheet"
        item_zoom.Click += self.ctx_tree_zoom
        ctx_menu.Items.Add(item_zoom)
        
        item_isolate = MenuItem()
        item_isolate.Header = "Check only this sheet"
        item_isolate.Click += self.ctx_tree_isolate
        ctx_menu.Items.Add(item_isolate)
        
        self.systemTree.ContextMenu = ctx_menu

    def ctx_tree_zoom(self, sender, args):
        self.tree_double_click(sender, args)

    def ctx_tree_isolate(self, sender, args):
        try:
            selected_node = self.systemTree.SelectedItem
            if not selected_node: return
            
            for node in self.vm.Sheets:
                node.IsChecked = False
                
            selected_node.IsChecked = True
        except Exception: pass

    def setup_master_tree_context_menu(self):
        from System.Windows.Controls import ContextMenu, MenuItem
        ctx_menu = ContextMenu()
        
        item_find = MenuItem()
        item_find.Header = "Select the same notes in the middle list"
        item_find.Click += self.ctx_master_locate_in_views
        ctx_menu.Items.Add(item_find)
        
        self.Tree_Master.ContextMenu = ctx_menu

    def ctx_master_locate_in_views(self, sender, args):
        try:
            selected_node = self.Tree_Master.SelectedItem
            if not selected_node or selected_node.NodeType != "MasterNote": return
            
            target_text = selected_node.Text
            
            self.clear_grid_selection()
            
            matching_count = 0
            for n in self.vm.CurrentNotes:
                if n.Text == target_text:
                    n.IsChecked = True
                    matching_count += 1
            
            self.Grid_Notes.Items.Refresh()
            self.update_action_buttons()
            if matching_count > 0:
                self.vm.StatusText = "Selected {} notes with the same text in the middle list.".format(matching_count)
            else:
                self.vm.report("No note in the middle list has the same text.", "info")
        except Exception: pass

    def setup_grid_context_menu(self):
        from System.Windows.Controls import ContextMenu, MenuItem
        ctx_menu = ContextMenu()
        
        item_locate_canvas = MenuItem()
        item_locate_canvas.Header = "Find in the notes file"
        item_locate_canvas.Click += self.ctx_grid_locate_in_canvas
        ctx_menu.Items.Add(item_locate_canvas)
        
        item_find = MenuItem()
        item_find.Header = "List the same notes across the project"
        item_find.Click += self.ctx_select_identical
        ctx_menu.Items.Add(item_find)
        
        item_unisolate = MenuItem()
        item_unisolate.Header = "List the sheet's notes again"
        item_unisolate.Click += self.ctx_unisolate
        ctx_menu.Items.Add(item_unisolate)
        
        item_apply = MenuItem()
        item_apply.Header = "Replace with the note selected in the notes file"
        item_apply.Click += self.replace_selected
        ctx_menu.Items.Add(item_apply)
        
        item_parent = MenuItem()
        item_parent.Header = "Find its sheet"
        item_parent.Click += self.ctx_select_parent
        ctx_menu.Items.Add(item_parent)
        
        item_highlight = MenuItem()
        item_highlight.Header = "Select all notes of its sheet"
        item_highlight.Click += self.ctx_highlight_children
        ctx_menu.Items.Add(item_highlight)
        
        self.Grid_Notes.ContextMenu = ctx_menu

    def ctx_grid_locate_in_canvas(self, sender, args):
        try:
            selected_items = list(self.Grid_Notes.SelectedItems)
            if not selected_items: return
            target_text = selected_items[0].Text
            
            match = next((m for m in self.vm.MasterNotes if m.Text == target_text), None)
            if match:
                self.vm.expand_all_master(True)
                for m in self.vm.MasterNotes: m.IsSelected = False
                match.IsSelected = True
                self.vm.SelectedMasterNote = match
                self.vm.StatusText = "Found the note in the notes file."
            else:
                self.vm.report(u"The note is not in the notes file: add it with \u25B6 or Add to notes file.", "info")
        except Exception: pass

    def ctx_select_identical(self, sender, args):
        try:
            selected_items = list(self.Grid_Notes.SelectedItems)
            if not selected_items: return
            target_text = selected_items[0].Text
            
            all_notes = self.vm.get_all_notes_in_nodes(self.vm.Sheets)
            matching_notes = [n for n in all_notes if n.Text == target_text]
            
            # Uncheck all sheets first to clear UI clutter
            for sheet in self.vm.Sheets:
                sheet.IsChecked = False
                
            # Populate CurrentNotes with ONLY these matching notes
            self.vm.CurrentNotes = matching_notes
            self.Grid_Notes.Items.Refresh()
            self.update_action_buttons()
            self.vm.StatusText = "Listed {} notes with the same text across the project.".format(len(matching_notes))
        except Exception: pass

    def ctx_unisolate(self, sender, args):
        try:
            selected_node = self.systemTree.SelectedItem
            self.vm.update_selected_sheet(selected_node)
            self.update_action_buttons()
            self.vm.StatusText = "Listed the sheet's notes again."
        except Exception: pass

    def ctx_select_parent(self, sender, args):
        try:
            selected_items = list(self.Grid_Notes.SelectedItems)
            if not selected_items: return
            
            item = selected_items[0]
            if hasattr(item, "ParentNode") and item.ParentNode:
                # Clear existing traces
                for node in self.vm.Sheets:
                    node.IsTraced = False
                    if hasattr(node, "Children") and node.Children:
                        for child in node.Children:
                            child.IsTraced = False
                            
                curr_node = getattr(item.ParentNode, "ParentNode", None)
                while curr_node:
                    curr_node.IsExpanded = True
                    curr_node = getattr(curr_node, "ParentNode", None)
                
                item.ParentNode.IsTraced = True
                
                try:
                    parent = getattr(item.ParentNode, "ParentNode", None)
                    if parent:
                        p_container = self.systemTree.ItemContainerGenerator.ContainerFromItem(parent)
                        if p_container:
                            p_container.IsExpanded = True
                            p_container.UpdateLayout()
                            c_container = p_container.ItemContainerGenerator.ContainerFromItem(item.ParentNode)
                            if c_container:
                                c_container.BringIntoView()
                    else:
                        container = self.systemTree.ItemContainerGenerator.ContainerFromItem(item.ParentNode)
                        if container:
                            container.BringIntoView()
                except: pass
        except Exception: pass

    def ctx_highlight_children(self, sender, args):
        try:
            selected_items = list(self.Grid_Notes.SelectedItems)
            if not selected_items: return
            
            target_parent = getattr(selected_items[0], "ParentNode", None)
            if not target_parent: return
            
            self.ctx_select_parent(sender, args)
            
            for node in self.vm.Sheets:
                node.IsChecked = False
                
            target_parent.IsChecked = True
            
            self.Grid_Notes.SelectAll()
        except Exception: pass


def main():
    xaml_file = os.path.join(os.path.dirname(__file__), "UI.xaml")
    window = ManageTextNotesWindow(xaml_file)
    window.show_dialog()

if __name__ == '__main__':
    main()
