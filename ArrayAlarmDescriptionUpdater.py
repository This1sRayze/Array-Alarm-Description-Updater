import json
import openpyxl
import tkinter as tk
from tkinter import filedialog, messagebox, ttk, scrolledtext
from pathlib import Path
import threading
from datetime import datetime
import os
import sys
import subprocess

class ArrayAlarmUpdaterUI:
    def __init__(self, root):
        self.root = root
        self.root.title("Array Alarm Description Updater")
        self.root.geometry("800x500")
        self.root.configure(bg='#f0f0f0')
        
        self.excel_path = None
        self.json_path = None
        
        # Color palette
        self.colors = {
            'primary': '#0078d4',
            'success': '#28a745',
            'accent': '#5c6bc0',
            'bg': '#f0f0f0',
            'card_bg': '#ffffff',
            'text': '#2c3e50',
            'muted': '#555555'
        }
        
        self.setup_styles()
        self.setup_ui()
    
    
    def setup_styles(self):
        """Configure custom styles"""
        style = ttk.Style()
        style.theme_use('clam')
        
        bg_color = '#f0f0f0'
        frame_bg = '#ffffff'
        
        style.configure('Title.TLabel', font=('Segoe UI', 14, 'bold'), background=bg_color, foreground='#2c3e50')
        style.configure('Header.TLabel', font=('Segoe UI', 10, 'bold'), background=frame_bg)
        style.configure('Info.TLabel', font=('Segoe UI', 9), background=frame_bg, foreground='#555555')
        style.configure('Card.TFrame', background=frame_bg, relief='flat', borderwidth=1)
        style.configure('Card.TLabelframe', background=frame_bg, relief='solid', borderwidth=1)
        style.configure('Card.TLabelframe.Label', font=('Segoe UI', 10, 'bold'), foreground='#2c3e50', background=frame_bg)
    
    def setup_ui(self):
        """Setup the UI with modern card-based layout"""
        # Outer container
        outer_container = tk.Frame(self.root, bg='#f0f0f0')
        outer_container.pack(fill=tk.BOTH, expand=True, padx=20, pady=20)
        
        # Title
        title_label = ttk.Label(outer_container, text="🔄 Array Alarm Description Updater", style='Title.TLabel')
        title_label.pack(pady=(0, 15))
        
        # Main content area with two columns
        content_frame = tk.Frame(outer_container, bg='#f0f0f0')
        content_frame.pack(fill=tk.BOTH, expand=True)
        
        left_column = tk.Frame(content_frame, bg='#f0f0f0')
        left_column.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 10))
        
        right_column = tk.Frame(content_frame, bg='#f0f0f0')
        right_column.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(10, 0))
        
        # File Selection Card
        file_frame = ttk.LabelFrame(left_column, text="📁 File Selection", style='Card.TLabelframe', padding=15)
        file_frame.pack(fill=tk.X, pady=(0, 10))
        
        # Excel file row
        excel_row = tk.Frame(file_frame, bg='#ffffff')
        excel_row.pack(fill=tk.X, pady=8)
        
        self.excel_btn = tk.Button(
            excel_row, 
            text="Excel File", 
            command=self.browse_excel,
            bg='#0078d4', 
            fg='white', 
            font=('Segoe UI', 9, 'bold'),
            relief='flat', 
            padx=15, 
            pady=8, 
            cursor='hand2',
            width=14
        )
        self.excel_btn.pack(side=tk.LEFT, padx=(0, 10))
        
        self.excel_var = tk.StringVar(value="No file selected")
        self.excel_label = ttk.Label(excel_row, textvariable=self.excel_var, style='Info.TLabel')
        self.excel_label.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        # JSON file row
        json_row = tk.Frame(file_frame, bg='#ffffff')
        json_row.pack(fill=tk.X, pady=8)
        
        self.json_btn = tk.Button(
            json_row, 
            text="JSON File", 
            command=self.browse_json,
            bg='#5c6bc0', 
            fg='white', 
            font=('Segoe UI', 9, 'bold'),
            relief='flat', 
            padx=15, 
            pady=8, 
            cursor='hand2',
            width=14
        )
        self.json_btn.pack(side=tk.LEFT, padx=(0, 10))
        
        self.json_var = tk.StringVar(value="No file selected")
        self.json_label = ttk.Label(json_row, textvariable=self.json_var, style='Info.TLabel')
        self.json_label.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        # Info Card
        info_frame = ttk.LabelFrame(left_column, text="ℹ️ Instructions", style='Card.TLabelframe', padding=15)
        info_frame.pack(fill=tk.X, pady=(0, 10))
        
        info_text = ttk.Label(
            info_frame, 
            text="1. Select an Excel file (SCADA_SIGNAL sheet)\n"
                 "   Columns: Area | DataBlock | Tag Name |\n"
                 "   Dest Tag | Index | Description\n"
                 "2. Select a JSON file with tags\n"
                 "3. Click 'Update Array Alarms'\n\n"
                 "In Dest Tag column, write field names\n"
                 "like: Alarm_Description, Label, etc.\n"
                 "Leave Index empty for single value label",
            style='Info.TLabel',
            justify=tk.LEFT
        )
        info_text.pack(anchor=tk.W)
        
        # Control Frame
        control_frame = tk.Frame(left_column, bg='#f0f0f0')
        control_frame.pack(fill=tk.X, pady=(10, 0))
        
        self.update_btn = tk.Button(
            control_frame, 
            text="🚀 Update Array Alarms", 
            command=self.run_update,
            bg='#28a745', 
            fg='white', 
            font=('Segoe UI', 10, 'bold'),
            relief='flat', 
            padx=30, 
            pady=12, 
            cursor='hand2',
            activebackground='#218838',
            activeforeground='white'
        )
        self.update_btn.pack(anchor=tk.CENTER)
        
        # Output Log Card
        log_frame = ttk.LabelFrame(right_column, text="📝 Output Log", style='Card.TLabelframe', padding=10)
        log_frame.pack(fill=tk.BOTH, expand=True)
        
        log_container = tk.Frame(log_frame, bg='#ffffff')
        log_container.pack(fill=tk.BOTH, expand=True)
        
        self.output_text = scrolledtext.ScrolledText(
            log_container, 
            height=25, 
            wrap=tk.WORD, 
            bg='#f8f9fa', 
            fg='#2c3e50', 
            font=('Consolas', 9), 
            relief='flat', 
            padx=10, 
            pady=10,
            state=tk.DISABLED
        )
        self.output_text.pack(fill=tk.BOTH, expand=True)
    
    def browse_excel(self):
        """Browse for Excel file"""
        file_path = filedialog.askopenfilename(
            title="Select Excel File",
            filetypes=[("Excel files", "*.xlsx"), ("All files", "*.*")]
        )
        if file_path:
            self.excel_path = file_path
            self.excel_var.set(Path(file_path).name)
            self.log(f"✓ Selected Excel: {Path(file_path).name}\n")
    
    def browse_json(self):
        """Browse for JSON file"""
        file_path = filedialog.askopenfilename(
            title="Select JSON File",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")]
        )
        if file_path:
            self.json_path = file_path
            self.json_var.set(Path(file_path).name)
            self.log(f"✓ Selected JSON: {Path(file_path).name}\n")
    
    def log(self, message):
        """Add text to output log"""
        self.output_text.config(state=tk.NORMAL)
        self.output_text.insert(tk.END, message)
        self.output_text.see(tk.END)
        self.output_text.config(state=tk.DISABLED)
        self.root.update()
    
    def run_update(self):
        """Run the update process in a separate thread"""
        if not self.excel_path or not self.json_path:
            messagebox.showerror("Error", "Please select both Excel and JSON files")
            return
        
        # Ask user to select output file with custom filename
        default_filename = f"{Path(self.json_path).stem}_array_updated.json"
        output_file = filedialog.asksaveasfilename(
            title="Save Updated JSON As",
            initialdir=str(Path(self.json_path).parent),
            initialfile=default_filename,
            defaultextension=".json",
            filetypes=[("JSON files", "*.json"), ("All files", "*.*")]
        )
        
        if not output_file:
            self.log("✗ Output file selection cancelled\n")
            return
        
        self.output_file = output_file
        self.update_btn.config(state=tk.DISABLED)
        thread = threading.Thread(target=self.update_array_alarms)
        thread.start()
    
    def update_array_alarms(self):
        """Main update logic for array alarms"""
        try:
            self.log("=" * 60 + "\n")
            self.log("Array Alarm Description Updater\n")
            self.log("=" * 60 + "\n\n")
            
            # Load array descriptions from SCADA_SIGNAL
            self.log(f"1. Loading array descriptions from SCADA_SIGNAL sheet...\n")
            array_alarms = self.load_array_alarms_from_excel()
            self.log(f"   Found {len(array_alarms)} alarm tags with array data\n\n")
            
            if len(array_alarms) == 0:
                self.log("⚠ No array alarm data found!\n")
                self.update_btn.config(state=tk.NORMAL)
                return
            
            # Load JSON
            self.log(f"2. Loading JSON from {Path(self.json_path).name}...\n")
            with open(self.json_path, 'r', encoding='utf-8') as f:
                tags_data = json.load(f)
            self.log("   JSON loaded successfully\n\n")
            
            # Update array alarm descriptions
            self.log(f"3. Updating array alarm descriptions...\n")
            updated = self.update_array_descriptions(tags_data.get("tags", []), array_alarms)
            self.log(f"   Total updates: {updated}\n\n")
            
            # Save updated JSON
            output_path = Path(self.output_file)
            
            self.log(f"4. Saving updated JSON to {output_path.name}...\n")
            with open(output_path, 'w', encoding='utf-8') as f:
                json.dump(tags_data, f, indent=2, ensure_ascii=False)
            
            self.log(f"\n✓ Complete! Updated file saved as: {output_path.name}\n")
            self.log("=" * 60 + "\n")
            
            messagebox.showinfo("Success", f"Updated {updated} array alarms successfully!\n\nOutput: {output_path}")
            
            # Open the output folder
            output_folder = str(output_path.parent)
            if sys.platform == 'win32':
                os.startfile(output_folder)
            elif sys.platform == 'darwin':
                subprocess.Popen(['open', output_folder])
            else:
                subprocess.Popen(['xdg-open', output_folder])
            
        except Exception as e:
            self.log(f"\n✗ Error: {str(e)}\n")
            messagebox.showerror("Error", f"An error occurred:\n{str(e)}")
        
        finally:
            self.update_btn.config(state=tk.NORMAL)
    
    def load_array_alarms_from_excel(self):
        """Load array alarm descriptions from SCADA_SIGNAL sheet"""
        array_alarms = {}  # {DataBlock|TagName|Index: {description, ending}}
        
        wb = openpyxl.load_workbook(self.excel_path)
        
        self.log(f"   Available sheets: {wb.sheetnames}\n")
        
        if "SCADA_SIGNAL" not in wb.sheetnames:
            self.log("   ⚠ SCADA_SIGNAL sheet not found!\n")
            return array_alarms
        
        ws = wb["SCADA_SIGNAL"]
        rows_processed = 0
        
        # Column positions (0-indexed)
        # A=0: Area, B=1: DataBlock, C=2: Tag Name, D=3: Dest Tag (Field Name), E=4: Index, F=5: Description
        area_col = 0
        datablock_col = 1
        tagname_col = 2
        dest_tag_col = 3
        index_col = 4
        desc_col = 5
        
        self.log(f"   Reading from columns:\n")
        self.log(f"     - A: Area\n")
        self.log(f"     - B: DataBlock\n")
        self.log(f"     - C: Tag Name\n")
        self.log(f"     - D: Dest Tag (e.g., Alarm_Description)\n")
        self.log(f"     - E: Index\n")
        self.log(f"     - F: Description\n\n")
        
        self.log(f"   Total rows in sheet: {ws.max_row}\n")
        self.log(f"   Scanning rows...\n\n")
        
        for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            # Log raw row data
            self.log(f"   Row {row_idx}: raw_data={row}, len={len(row) if row else 0}\n")
            
            if not row or len(row) <= datablock_col:
                self.log(f"      ⊘ Skipping - row is empty or too short\n")
                continue
            
            if not row[datablock_col]:
                self.log(f"      ⊘ Skipping - DataBlock column empty\n")
                continue
            
            try:
                data_block = str(row[datablock_col]).strip() if row[datablock_col] else None
                tag_name = str(row[tagname_col]).strip() if len(row) > tagname_col and row[tagname_col] else None
                index_val = row[index_col] if len(row) > index_col and row[index_col] is not None else None
                dest_tag = str(row[dest_tag_col]).strip() if len(row) > dest_tag_col and row[dest_tag_col] else None
                description = str(row[desc_col]).strip() if len(row) > desc_col and row[desc_col] else None
                
                # Log what we read from the row
                desc_preview = description[:30] if description else 'None'
                self.log(f"   Row {row_idx}: DB={data_block}, Tag={tag_name}, Index={index_val}, Dest_Tag={dest_tag}, Desc={desc_preview}\n")
                
                if not data_block or not tag_name or not dest_tag or not description:
                    skip_reason = []
                    if not data_block:
                        skip_reason.append("DataBlock empty")
                    if not tag_name:
                        skip_reason.append("TagName empty")
                    if not dest_tag:
                        skip_reason.append("Dest Tag empty")
                    if not description:
                        skip_reason.append("Description empty")
                    self.log(f"      ⊘ Skipping row - {', '.join(skip_reason)}\n")
                    continue
                
                # Handle index: use -1 if empty (for single value), otherwise convert to integer
                if index_val is None or index_val == "":
                    array_index = -1  # Special marker for single value (no array)
                else:
                    array_index = int(index_val)
                
                # Include dest tag (field name) and index in key
                key = f"{data_block}|{tag_name}|{array_index}|{dest_tag}"
                
                # Store with dest tag (field name) per index
                array_alarms[key] = {
                    'description': description,
                    'dest_tag': dest_tag
                }
                rows_processed += 1
            
            except (ValueError, TypeError, IndexError) as e:
                pass
        
        skipped = ws.max_row - 1 - rows_processed
        self.log(f"   Processed {rows_processed} array elements\n")
        if skipped > 0:
            self.log(f"   ⚠ Skipped {skipped} rows (missing data in required columns)\n")
        return array_alarms
    
    def update_array_descriptions(self, tags_list, array_alarms, parent_data_block=None):
        """Recursively find and update array alarm descriptions"""
        updated_count = 0
        
        for tag in tags_list:
            current_data_block = parent_data_block
            
            # Track the current data block/folder
            if tag.get("tagType") == "Folder":
                current_data_block = tag.get("name")
            
            # For UDT instances with alarm configuration
            if tag.get("tagType") == "UdtInstance":
                alarm_name = tag.get("name")
                
                # Get DataBlock from parameters if available
                data_block_param = tag.get("parameters", {}).get("DataBlock", {}).get("value")
                if data_block_param:
                    data_block = data_block_param
                else:
                    data_block = current_data_block
                
                # Now we need to group by index and find matching descriptions
                # Find Configuration folder
                for config_tag in tag.get("tags", []):
                    if config_tag.get("name") == "Configuration" and config_tag.get("tagType") == "Folder":
                        
                        # Process each sub_tag in Configuration
                        for sub_tag in config_tag.get("tags", []):
                            sub_tag_name = sub_tag.get("name")
                            
                            # Collect matching descriptions for this field from array_alarms
                            descriptions_dict = {}
                            for key, data in array_alarms.items():
                                # Parse key: DataBlock|TagName|Index|FieldName
                                parts = key.rsplit('|', 1)
                                if len(parts) == 2:
                                    tag_key = parts[0]
                                    field_in_key = parts[1]
                                    
                                    # Further parse to get the index
                                    tag_parts = tag_key.rsplit('|', 1)
                                    if len(tag_parts) == 2:
                                        db_tag_key = tag_parts[0]
                                        index = int(tag_parts[1])
                                        
                                        # Check if this matches current tag and field
                                        if db_tag_key == f"{data_block}|{alarm_name}" and field_in_key == sub_tag_name:
                                            descriptions_dict[index] = data.get('description', '')
                            
                            # If we have matching descriptions, update accordingly
                            if descriptions_dict:
                                # Check if this is a single value (index == -1)
                                if -1 in descriptions_dict and len(descriptions_dict) == 1:
                                    # Single value, not an array
                                    sub_tag["value"] = descriptions_dict[-1]
                                    self.log(f"   ✓ {data_block}|{alarm_name} -> {sub_tag_name} = {descriptions_dict[-1]}\n")
                                    updated_count += 1
                                else:
                                    # Array of values
                                    max_index = max(descriptions_dict.keys())
                                    array_descriptions = [descriptions_dict.get(i, "") for i in range(max_index + 1)]
                                    sub_tag["value"] = array_descriptions
                                    self.log(f"   ✓ {data_block}|{alarm_name} -> {sub_tag_name} [Array with {len(array_descriptions)} items]\n")
                                    updated_count += 1
                
                # Recursively process nested tags
                if len(tag.get("tags", [])) > 0:
                    updated_count += self.update_array_descriptions(
                        tag.get("tags", []), 
                        array_alarms, 
                        current_data_block
                    )
            
            # Recursively process Folder tags
            elif tag.get("tagType") == "Folder" and "tags" in tag:
                updated_count += self.update_array_descriptions(
                    tag.get("tags", []), 
                    array_alarms, 
                    current_data_block
                )
        
        return updated_count

def main():
    root = tk.Tk()
    app = ArrayAlarmUpdaterUI(root)
    root.mainloop()

if __name__ == "__main__":
    main()
