# -*- coding: utf-8 -*-
import os
import io
import json
import uuid
from pyrevit import forms, revit, script, DB
from System.Collections.Generic import List

from data_model import MasterNote, SheetItem, NoteItem, SheetSetNode

doc = revit.doc
uidoc = revit.uidoc
cfg = script.get_config()

class ManageTextNotesViewModel(forms.Reactive):
    def __init__(self):
        forms.Reactive.__init__(self)
        
        self._sheets = []
        self._current_notes = []
        
        self._master_notes = []
        self._filtered_master_notes = []
        self._master_tree = []
        self._selected_master_note = None
        self._master_search_text = ""
        
        self._status_text = "Ready."
        self._file_path = "Unsaved Canvas"
        
        # UI Button States
        self._can_tree_select_all = False
        self._can_tree_select_none = False
        self._can_tree_expand_all = False
        self._can_tree_collapse_all = False
        
        self._can_grid_select_all = False
        self._can_grid_select_none = False
        
        self._can_master_expand_all = True
        self._can_master_collapse_all = True
        
        self._can_replace_selected = False
        self._can_replace_all = False
        
        self.ActionCallback = None
        # the window colours the status line by severity ("fail" | "warn" | "ok" | "info"; None: plain)
        self.StatusCallback = None
        self.StatusSev = None
        self._next_sev = None
        self._update_errors = []
        
        self.initialize_data()

    @property
    def Sheets(self): return self._sheets
    @Sheets.setter
    def Sheets(self, value):
        self._sheets = value
        self.OnPropertyChanged('Sheets')

    @property
    def CurrentNotes(self): return self._current_notes
    @CurrentNotes.setter
    def CurrentNotes(self, value):
        self._current_notes = value
        self.OnPropertyChanged('CurrentNotes')

    @property
    def MasterNotes(self): return self._master_notes
    @MasterNotes.setter
    def MasterNotes(self, value):
        self._master_notes = value
        self.OnPropertyChanged('MasterNotes')
        self.filter_master_notes()

    @property
    def FilteredMasterNotes(self): return self._filtered_master_notes
    @FilteredMasterNotes.setter
    def FilteredMasterNotes(self, value):
        self._filtered_master_notes = value
        self.OnPropertyChanged('FilteredMasterNotes')
        self.build_master_tree()

    @property
    def MasterTree(self): return self._master_tree
    @MasterTree.setter
    def MasterTree(self, value):
        self._master_tree = value
        self.OnPropertyChanged('MasterTree')

    @property
    def SelectedMasterNote(self): return self._selected_master_note
    @SelectedMasterNote.setter
    def SelectedMasterNote(self, value):
        self._selected_master_note = value
        self.OnPropertyChanged('SelectedMasterNote')

    @property
    def MasterSearchText(self): return self._master_search_text
    @MasterSearchText.setter
    def MasterSearchText(self, value):
        self._master_search_text = value
        self.OnPropertyChanged('MasterSearchText')
        self.filter_master_notes()

    @property
    def StatusText(self): return self._status_text
    @StatusText.setter
    def StatusText(self, value):
        self._status_text = value
        self.StatusSev, self._next_sev = self._next_sev, None
        self.OnPropertyChanged('StatusText')
        if self.StatusCallback:
            self.StatusCallback(self.StatusSev)

    def report(self, text, sev=None):
        """Show a result or a problem in the window's status line, in the colour of its severity."""
        self._next_sev = sev
        self.StatusText = text

    @property
    def FilePath(self): return self._file_path
    @FilePath.setter
    def FilePath(self, value):
        self._file_path = value
        self.OnPropertyChanged('FilePath')

    # --- Button States ---
    @property
    def CanTreeSelectAll(self): return self._can_tree_select_all
    @CanTreeSelectAll.setter
    def CanTreeSelectAll(self, value):
        self._can_tree_select_all = value
        self.OnPropertyChanged('CanTreeSelectAll')

    @property
    def CanTreeSelectNone(self): return self._can_tree_select_none
    @CanTreeSelectNone.setter
    def CanTreeSelectNone(self, value):
        self._can_tree_select_none = value
        self.OnPropertyChanged('CanTreeSelectNone')

    @property
    def CanTreeExpandAll(self): return self._can_tree_expand_all
    @CanTreeExpandAll.setter
    def CanTreeExpandAll(self, value):
        self._can_tree_expand_all = value
        self.OnPropertyChanged('CanTreeExpandAll')

    @property
    def CanTreeCollapseAll(self): return self._can_tree_collapse_all
    @CanTreeCollapseAll.setter
    def CanTreeCollapseAll(self, value):
        self._can_tree_collapse_all = value
        self.OnPropertyChanged('CanTreeCollapseAll')

    @property
    def CanGridSelectAll(self): return self._can_grid_select_all
    @CanGridSelectAll.setter
    def CanGridSelectAll(self, value):
        self._can_grid_select_all = value
        self.OnPropertyChanged('CanGridSelectAll')

    @property
    def CanGridSelectNone(self): return self._can_grid_select_none
    @CanGridSelectNone.setter
    def CanGridSelectNone(self, value):
        self._can_grid_select_none = value
        self.OnPropertyChanged('CanGridSelectNone')

    @property
    def CanMasterExpandAll(self): return self._can_master_expand_all
    @CanMasterExpandAll.setter
    def CanMasterExpandAll(self, value):
        self._can_master_expand_all = value
        self.OnPropertyChanged('CanMasterExpandAll')

    @property
    def CanMasterCollapseAll(self): return self._can_master_collapse_all
    @CanMasterCollapseAll.setter
    def CanMasterCollapseAll(self, value):
        self._can_master_collapse_all = value
        self.OnPropertyChanged('CanMasterCollapseAll')

    @property
    def CanReplaceSelected(self): return self._can_replace_selected
    @CanReplaceSelected.setter
    def CanReplaceSelected(self, value):
        self._can_replace_selected = value
        self.OnPropertyChanged('CanReplaceSelected')

    @property
    def CanReplaceAll(self): return self._can_replace_all
    @CanReplaceAll.setter
    def CanReplaceAll(self, value):
        self._can_replace_all = value
        self.OnPropertyChanged('CanReplaceAll')

    def evaluate_states(self):
        # Tree Check States
        has_unchecked = False
        has_checked = False
        
        # Tree Expand States
        has_collapsed = False
        has_expanded = False
        
        def traverse_tree(nodes):
            for n in nodes:
                # Need `nonlocal` equivalent in Py2, so use list trick
                state_flags[0] = state_flags[0] or (n.IsChecked != True)
                state_flags[1] = state_flags[1] or (n.IsChecked == True)
                state_flags[2] = state_flags[2] or (n.IsExpanded == False and hasattr(n, 'Children') and n.Children)
                state_flags[3] = state_flags[3] or (n.IsExpanded == True and hasattr(n, 'Children') and n.Children)
                
                if hasattr(n, 'Children') and n.Children:
                    traverse_tree(n.Children)
                    
        if self.Sheets:
            state_flags = [False, False, False, False]
            traverse_tree(self.Sheets)
            self.CanTreeSelectAll = state_flags[0]
            self.CanTreeSelectNone = state_flags[1]
            self.CanTreeExpandAll = state_flags[2]
            self.CanTreeCollapseAll = state_flags[3]
        else:
            self.CanTreeSelectAll = False
            self.CanTreeSelectNone = False
            self.CanTreeExpandAll = False
            self.CanTreeCollapseAll = False
            
        # Grid Check States
        self.CanGridSelectAll = False
        self.CanGridSelectNone = False

        if self.ActionCallback:
            self.ActionCallback()

    def inject_callbacks(self, nodes):
        for n in nodes:
            n.StateCallback = self.evaluate_states
            if hasattr(n, 'Children') and n.Children:
                self.inject_callbacks(n.Children)

    def build_master_tree(self):
        from data_model import ProjectNode
        projects = {}
        for note in self.FilteredMasterNotes:
            p_name = note.Project if note.Project else "Uncategorized"
            if p_name not in projects:
                projects[p_name] = ProjectNode(p_name)
            
            projects[p_name].Children.append(note)
            note.ParentNode = projects[p_name]
            
        self.MasterTree = sorted(projects.values(), key=lambda p: p.Name)

    # --- Methods ---

    def initialize_data(self):
        self.scan_active()

    def load_master_file(self, filepath):
        self.FilePath = filepath
        cfg.master_notes_file = filepath
        script.save_config()
        
        loaded_notes = []
        try:
            if filepath.lower().endswith('.json'):
                with io.open(filepath, 'r', encoding='utf-8') as f:
                    data = json.load(f)
                    for item in data:
                        loaded_notes.append(MasterNote(
                            key=item.get("Key", ""),
                            text=item.get("Text", ""),
                            parent_key=item.get("ParentKey", ""),
                            project=item.get("Project", "")
                        ))
            else:
                # Fallback for old txt format
                with io.open(filepath, 'r', encoding='utf-8') as f:
                    for line in f:
                        parts = line.strip().split('\t')
                        if len(parts) >= 2:
                            key = parts[0]
                            text = parts[1]
                            parent = parts[2] if len(parts) > 2 else ""
                            if text:
                                loaded_notes.append(MasterNote(key, text, parent, ""))
                                
            self.MasterNotes = loaded_notes
            self.StatusText = "Opened {} notes from {}.".format(len(self.MasterNotes), os.path.basename(filepath))
        except Exception as e:
            self.report("The notes file was not read: {}".format(str(e)), "fail")



    def export_selected_to_new_file(self, selected_notes):
        import datetime
        timestamp = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M")
        default_name = 'ExportedNotes_{}.json'.format(timestamp)
        filepath = forms.save_file(file_ext='json', default_name=default_name, title="Export Selected Notes")
        if not filepath:
            return
        
        project_name = doc.Title
        data = []
        for item in selected_notes:
            data.append({
                "Key": str(uuid.uuid4())[:8],
                "Text": item.Text,
                "ParentKey": "",
                "Project": project_name
            })
            
        try:
            with io.open(filepath, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
            self.report("Exported {} notes to {}.".format(len(selected_notes), filepath), "ok")
        except Exception as e:
            self.report("The notes were not exported: {}".format(str(e)), "fail")

    def save_master_file(self, save_as=False):
        filepath = self.FilePath
        # no notes file open yet (FilePath is the "Unsaved Canvas" label, not a path): ask where to save
        has_file = bool(filepath) and os.path.isabs(filepath)
        if save_as or not has_file:
            import datetime
            timestamp = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M")
            default_name = 'NotesFile_{}.json'.format(timestamp)
            filepath = forms.save_file(file_ext='json', default_name=default_name, title="Save Notes File")
            if not filepath:
                self.report("Not saved: no file was chosen.", "info")
                return
            self.FilePath = filepath
            cfg.master_notes_file = filepath
            script.save_config()
            
        # If the file path is a .txt, prompt to save as JSON instead
        filepath = self.FilePath
        if filepath.lower().endswith('.txt'):
            filepath = filepath[:-4] + ".json"
            self.FilePath = filepath
            cfg.master_notes_file = filepath
            script.save_config()

        try:
            data = []
            for n in self.MasterNotes:
                data.append({
                    "Key": n.Key,
                    "Text": n.Text,
                    "ParentKey": n.ParentKey,
                    "Project": n.Project
                })
            with io.open(filepath, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
            self.report("Saved {} notes to {}.".format(len(self.MasterNotes), os.path.basename(filepath)), "ok")
        except Exception as e:
            self.report("The notes file was not saved: {}".format(str(e)), "fail")

    def pick_file(self):
        filepath = forms.pick_file(file_ext='json', title="Select Notes File")
        if not filepath:
            filepath = forms.pick_file(file_ext='txt', title="Select Legacy Notes File")
        if filepath:
            self.load_master_file(filepath)

    def filter_master_notes(self):
        if not self.MasterSearchText:
            self.FilteredMasterNotes = self.MasterNotes
            return
            
        search_lower = self.MasterSearchText.lower()
        filtered = []
        for note in self.MasterNotes:
            if search_lower in note.Text.lower() or search_lower in note.Project.lower() or search_lower in note.Key.lower():
                filtered.append(note)
        self.FilteredMasterNotes = filtered

    def add_new_master_note(self):
        new_key = str(uuid.uuid4())[:8]
        new_note = MasterNote(key=new_key, text="New Note", project=doc.Title)
        new_note.IsEditing = True
        self.MasterNotes.insert(0, new_note)
        self.MasterNotes = list(self.MasterNotes)
        self.filter_master_notes()
        self.expand_all_master(True)
        self.SelectedMasterNote = new_note
        self.StatusText = "Added a note."

    def add_note_below(self, master_note):
        try:
            idx = self.MasterNotes.index(master_note)
            new_key = str(uuid.uuid4())[:8]
            new_note = MasterNote(key=new_key, text="New Note", project=doc.Title)
            new_note.IsEditing = True
            self.MasterNotes.insert(idx + 1, new_note)
            self.MasterNotes = list(self.MasterNotes)
            self.filter_master_notes()
            self.expand_all_master(True)
            self.SelectedMasterNote = new_note
            self.StatusText = "Added a note."
        except Exception as e:
            self.report("The note was not added: " + str(e), "fail")

    def delete_specific_master_note(self, master_note):
        res = forms.alert("Take this note out of the notes file?", title="Manage Text Notes", yes=True, no=True)
        if res:
            try:
                self.MasterNotes.remove(master_note)
                self.MasterNotes = list(self.MasterNotes)
                if self.SelectedMasterNote == master_note:
                    self.SelectedMasterNote = None
                self.filter_master_notes()
                self.expand_all_master(True)
                self.StatusText = "Took the note out."
            except Exception as e:
                self.report("The note was not taken out: " + str(e), "fail")

    def append_project_notes_to_master(self, note_items):
        count = 0
        project_name = doc.Title
        for item in note_items:
            # Check if text already exists
            exists = any(m.Text == item.Text for m in self.MasterNotes)
            if not exists:
                new_key = str(uuid.uuid4())[:8]
                new_note = MasterNote(key=new_key, text=item.Text, project=project_name)
                self.MasterNotes.append(new_note)
                count += 1
        
        if count > 0:
            self.MasterNotes = list(self.MasterNotes)
            self.filter_master_notes()
            self.expand_all_master(True)
            self.report("Added {} notes to the notes file.".format(count), "ok")
        else:
            self.report("Nothing added: the notes file has these notes already.", "info")

    def get_notes_from_checked_sheets(self):
        notes = []
        def traverse(nodes):
            for n in nodes:
                if getattr(n, 'NodeType', '') == "Sheet" and n.IsChecked:
                    notes.extend(n.Notes)
                if hasattr(n, 'Children') and n.Children:
                    traverse(n.Children)
        traverse(self.Sheets)
        return notes

    # --- Revit Data Gathering ---
    def _get_text_notes_for_sheet(self, sheet):
        notes = []
        
        # Notes directly on the sheet
        sheet_notes = (DB.FilteredElementCollector(doc, sheet.Id)
                 .OfClass(DB.TextNote)
                 .ToElements())
        for n in sheet_notes:
            notes.append(NoteItem(n, viewport=None, sheet=sheet))

        # Notes inside viewports on the sheet
        for vp_id in sheet.GetAllViewports():
            vp = doc.GetElement(vp_id)
            view = doc.GetElement(vp.ViewId)
            
            vp_notes = (DB.FilteredElementCollector(doc, view.Id)
                        .OfClass(DB.TextNote)
                        .ToElements())
            for n in vp_notes:
                notes.append(NoteItem(n, viewport=vp, sheet=sheet))
                
        return notes

    def build_sheet_node(self, sheet):
        notes = self._get_text_notes_for_sheet(sheet)
        if notes:
            return SheetItem(sheet, notes)
        return None

    def scan_active(self):
        active_view = doc.ActiveView
        if isinstance(active_view, DB.ViewSheet):
            self.StatusText = "Reading the active sheet..."
            root = SheetSetNode("Current View")
            s_node = self.build_sheet_node(active_view)
            if s_node:
                s_node.ParentNode = root
                root.Children.append(s_node)
            self.Sheets = [root]
            self.inject_callbacks(self.Sheets)
            self.evaluate_states()
            self.StatusText = "Read the active sheet: {} notes.".format(len(self.get_all_notes_in_nodes(self.Sheets)))
        else:
            self.scan_project()
            self.report("The active view is not a sheet, so every sheet was read. " + self.StatusText, "info")

    def scan_project(self):
        self.StatusText = "Reading every sheet with text notes..."
        tree_nodes = []
        
        # All Sheets Node
        all_sheets = DB.FilteredElementCollector(doc).OfClass(DB.ViewSheet).ToElements()
        all_sheets = sorted(all_sheets, key=lambda s: s.SheetNumber)
        
        all_node = SheetSetNode("< All Sheets >")
        for sheet in all_sheets:
            s_node = self.build_sheet_node(sheet)
            if s_node:
                s_node.ParentNode = all_node
                all_node.Children.append(s_node)
        if all_node.Children:
            tree_nodes.append(all_node)
            
        # Print Sets Nodes
        sheet_sets = DB.FilteredElementCollector(doc).OfClass(DB.ViewSheetSet).ToElements()
        for sset in sorted(sheet_sets, key=lambda s: s.Name):
            sset_node = SheetSetNode(sset.Name)
            for sheet in sset.Views:
                if isinstance(sheet, DB.ViewSheet):
                    s_node = self.build_sheet_node(sheet)
                    if s_node:
                        s_node.ParentNode = sset_node
                        sset_node.Children.append(s_node)
            if sset_node.Children:
                tree_nodes.append(sset_node)
                
        self.Sheets = tree_nodes
        self.inject_callbacks(tree_nodes)
        self.evaluate_states()
        self.StatusText = "Read {} sheet sets.".format(len(tree_nodes)-1)

    def get_all_notes_in_nodes(self, nodes):
        notes = []
        for node in nodes:
            if hasattr(node, "Notes") and node.Notes:
                notes.extend(node.Notes)
            elif hasattr(node, "Children") and node.Children:
                notes.extend(self.get_all_notes_in_nodes(node.Children))
        return notes

    def update_selected_sheet(self, selected_node):
        if not selected_node:
            self.CurrentNotes = self.get_all_notes_in_nodes(self.Sheets)
            return

        if selected_node.NodeType == "SheetSet":
            self.CurrentNotes = self.get_all_notes_in_nodes([selected_node])
        else:
            self.CurrentNotes = selected_node.Notes
        self.evaluate_states()

    def select_all_sheets(self, state=True):
        def set_checked(nodes, st):
            for n in nodes:
                n.IsChecked = st
                if hasattr(n, "Children") and n.Children:
                    set_checked(n.Children, st)
        set_checked(self.Sheets, state)
        self.evaluate_states()

    def expand_all_sheets(self, state=True):
        def set_expanded(nodes, st):
            for n in nodes:
                n.IsExpanded = st
                if hasattr(n, "Children") and n.Children:
                    set_expanded(n.Children, st)
        set_expanded(self.Sheets, state)
        self.evaluate_states()

    def expand_all_master(self, state=True):
        def set_expanded(nodes, st):
            for n in nodes:
                n.IsExpanded = st
                if hasattr(n, "Children") and n.Children:
                    set_expanded(n.Children, st)
        if self.MasterTree:
            set_expanded(self.MasterTree, state)

    def select_all_grid(self, state=True):
        pass

    def zoom_to_note(self, note_item):
        if not note_item: return
        
        sheet = note_item.Sheet
        viewport = note_item.Viewport
        
        try:
            if doc.ActiveView.Id != sheet.Id:
                uidoc.ActiveView = sheet
                
            elem = doc.GetElement(note_item.Id)
            elem_ids = List[DB.ElementId]([note_item.Id])
            uidoc.Selection.SetElementIds(elem_ids)
            
            # Constant context padding to ensure note is visible 
            # and absorbs any Viewport coordinate transform inaccuracies.
            # 0.6 feet (~7 inches) on the sheet provides good readability context.
            MIN_CONTEXT_SIZE = 0.6 
            CONTEXT_MULTIPLIER = 1.2

            if viewport:
                view = doc.GetElement(viewport.ViewId)
                bbox_view = elem.get_BoundingBox(view)
                if bbox_view:
                    # Use native API for 100% accurate coordinate mapping
                    try:
                        proj_to_sheet = viewport.GetProjectionToSheetTransform()
                        model_to_proj = view.GetModelToProjectionTransform()
                        total_transform = proj_to_sheet.Multiply(model_to_proj)
                        
                        min_pt = bbox_view.Min
                        max_pt = bbox_view.Max
                        
                        # Transform corner points to sheet coordinates
                        sheet_min = total_transform.OfPoint(min_pt)
                        sheet_max = total_transform.OfPoint(max_pt)
                        
                        sheet_center_x = (sheet_min.X + sheet_max.X) / 2.0
                        sheet_center_y = (sheet_min.Y + sheet_max.Y) / 2.0
                        
                        width = abs(sheet_max.X - sheet_min.X)
                        height = abs(sheet_max.Y - sheet_min.Y)
                        
                        new_width = max(width * CONTEXT_MULTIPLIER, MIN_CONTEXT_SIZE)
                        new_height = max(height * CONTEXT_MULTIPLIER, MIN_CONTEXT_SIZE)
                        
                        new_min = DB.XYZ(sheet_center_x - new_width/2.0, sheet_center_y - new_height/2.0, 0)
                        new_max = DB.XYZ(sheet_center_x + new_width/2.0, sheet_center_y + new_height/2.0, 0)
                        
                        for uiview in uidoc.GetOpenUIViews():
                            if uiview.ViewId == sheet.Id:
                                uiview.ZoomAndCenterRectangle(new_min, new_max)
                                break
                    except Exception:
                        # Fallback for Revit < 2024
                        # Calculate center based on CropBox (Model Space) to Viewport Box (Sheet Space)
                        crop_box = view.CropBox
                        
                        # In model space, this is the center of the cropped view
                        v_center_model_x = (crop_box.Min.X + crop_box.Max.X) / 2.0
                        v_center_model_y = (crop_box.Min.Y + crop_box.Max.Y) / 2.0
                        
                        vp_outline = viewport.GetBoxOutline()
                        vp_center_x = (vp_outline.MinimumPoint.X + vp_outline.MaximumPoint.X) / 2.0
                        vp_center_y = (vp_outline.MinimumPoint.Y + vp_outline.MaximumPoint.Y) / 2.0
                        
                        # Correct Y center if View Title is at the bottom
                        try:
                            label_outline = viewport.GetLabelOutline()
                            if label_outline.MinimumPoint.Y <= vp_outline.MinimumPoint.Y + 0.05:
                                true_bottom_y = label_outline.MaximumPoint.Y
                                vp_center_y = (vp_outline.MaximumPoint.Y + true_bottom_y) / 2.0
                        except:
                            pass
                        
                        vp_scale = 1.0 / view.Scale if view.Scale != 0 else 1.0
                        
                        n_center_model_x = (bbox_view.Min.X + bbox_view.Max.X) / 2.0
                        n_center_model_y = (bbox_view.Min.Y + bbox_view.Max.Y) / 2.0
                        
                        # Distance from center of view to note (in Model Space)
                        delta_x_model = n_center_model_x - v_center_model_x
                        delta_y_model = n_center_model_y - v_center_model_y
                        
                        try:
                            rot = viewport.Rotation
                        except:
                            rot = 0 # Default if property missing
                            
                        # Apply viewport rotation on sheet
                        if str(rot) == "Clockwise" or str(rot) == "1":
                            sheet_delta_x = delta_y_model * vp_scale
                            sheet_delta_y = -delta_x_model * vp_scale
                            width = abs(bbox_view.Max.Y - bbox_view.Min.Y) * vp_scale
                            height = abs(bbox_view.Max.X - bbox_view.Min.X) * vp_scale
                        elif str(rot) == "Counterclockwise" or str(rot) == "2":
                            sheet_delta_x = -delta_y_model * vp_scale
                            sheet_delta_y = delta_x_model * vp_scale
                            width = abs(bbox_view.Max.Y - bbox_view.Min.Y) * vp_scale
                            height = abs(bbox_view.Max.X - bbox_view.Min.X) * vp_scale
                        else:
                            sheet_delta_x = delta_x_model * vp_scale
                            sheet_delta_y = delta_y_model * vp_scale
                            width = abs(bbox_view.Max.X - bbox_view.Min.X) * vp_scale
                            height = abs(bbox_view.Max.Y - bbox_view.Min.Y) * vp_scale
                            
                        sheet_center_x = vp_center_x + sheet_delta_x
                        sheet_center_y = vp_center_y + sheet_delta_y
                        
                        new_width = max(width * CONTEXT_MULTIPLIER, MIN_CONTEXT_SIZE)
                        new_height = max(height * CONTEXT_MULTIPLIER, MIN_CONTEXT_SIZE)
                        
                        new_min = DB.XYZ(sheet_center_x - new_width/2.0, sheet_center_y - new_height/2.0, 0)
                        new_max = DB.XYZ(sheet_center_x + new_width/2.0, sheet_center_y + new_height/2.0, 0)
                        
                        for uiview in uidoc.GetOpenUIViews():
                            if uiview.ViewId == sheet.Id:
                                uiview.ZoomAndCenterRectangle(new_min, new_max)
                                break
                else:
                    uidoc.ShowElements(elem_ids)
            else:
                bbox = elem.get_BoundingBox(sheet)
                if bbox:
                    min_pt = bbox.Min
                    max_pt = bbox.Max
                    
                    center = (min_pt + max_pt) / 2.0
                    width = max_pt.X - min_pt.X
                    height = max_pt.Y - min_pt.Y
                    
                    new_width = max(width * CONTEXT_MULTIPLIER, MIN_CONTEXT_SIZE)
                    new_height = max(height * CONTEXT_MULTIPLIER, MIN_CONTEXT_SIZE)
                    
                    new_min = DB.XYZ(center.X - new_width/2.0, center.Y - new_height/2.0, min_pt.Z)
                    new_max = DB.XYZ(center.X + new_width/2.0, center.Y + new_height/2.0, max_pt.Z)
                    
                    for uiview in uidoc.GetOpenUIViews():
                        if uiview.ViewId == sheet.Id:
                            uiview.ZoomAndCenterRectangle(new_min, new_max)
                            break
                else:
                    uidoc.ShowElements(elem_ids)
                
        except Exception as e:
            self.report("Could not zoom to the note: {}".format(str(e)), "warn")

    def update_note(self, note_item, master_note):
        # Kept for single-updates if needed elsewhere, but using transaction outside.
        if not note_item or not master_note:
            return False
            
        note_elem = note_item.Element
        new_text = master_note.Text

        if note_elem.Text == new_text:
            return False

        try:
            note_elem.Text = new_text
            note_item.Text = new_text.replace('\r', ' ').replace('\n', ' ')
            return True
        except Exception as e:
            self._update_errors.append(str(e))
            return False

    def replace_selected_project_notes(self, selected_notes):
        if not self.SelectedMasterNote:
            self.report("Select the note to use in the notes file on the right first.", "warn")
            return
            
        count = 0
        self._update_errors = []
        try:
            with revit.Transaction("Batch Update Text Notes"):
                for note_item in selected_notes:
                    if self.update_note(note_item, self.SelectedMasterNote):
                        count += 1
        except Exception as e:
            self.report("The notes were not replaced: {}".format(e), "fail")
            return
                
        self._report_replaced("Replaced {} notes.".format(count))

    def _report_replaced(self, text):
        errors = getattr(self, "_update_errors", None) or []
        if errors:
            self.report("{} {} notes were not changed: {}".format(text, len(errors), errors[0]), "warn")
        else:
            self.report(text, "ok")

    def replace_all_checked_sheets(self):
        if not self.SelectedMasterNote:
            self.report("Select the note to use in the notes file on the right first.", "warn")
            return

        checked_sheets = []
        def get_checked(nodes):
            for n in nodes:
                if n.NodeType == "Sheet" and n.IsChecked:
                    checked_sheets.append(n)
                if hasattr(n, "Children") and n.Children:
                    get_checked(n.Children)
                    
        get_checked(self.Sheets)
        
        unique_sheets = {s.Id: s for s in checked_sheets}.values()

        if not unique_sheets:
            self.report("Check the sheets first.", "warn")
            return

        count = 0
        self._update_errors = []
        with revit.TransactionGroup("Batch Replace Text Notes"):
            for sheet in unique_sheets:
                for note in sheet.Notes:
                    if self.update_note(note, self.SelectedMasterNote):
                        count += 1
                        
        self._report_replaced("Replaced {} notes on {} sheets.".format(count, len(unique_sheets)))
