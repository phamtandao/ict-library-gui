import tkinter as tk
from tkinter import filedialog, messagebox, Toplevel, scrolledtext
from tkinter import ttk
import os
import sys
import pandas as pd
from bs4 import BeautifulSoup
import re
import csv
import json
import pyodbc

class ICTLibraryGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("ICT Library Exporter")
        self.root.geometry("800x600")
        
        self.bom_file = ""
        self.testplan_file = ""
        self.output_file = ""
        
        # Load filter config
        self.filter_config_file = os.path.join(os.path.dirname(__file__), "filter_config.json")
        self.filter_prefixes = self.load_filter_config()
        
        # Load SQL config
        self.config = self.load_config()
        self.selected_file = None
        
        self.create_widgets()
    
    def load_filter_config(self):
        """Load filter prefixes from config file"""
        default_prefixes = ['FD', 'H', 'PG', 'SH', 'Z_', 'TP', 'R', 'PR', 'C', 'PC', 'L', 'PL', 'MH', 'PFB']
        if os.path.exists(self.filter_config_file):
            try:
                import json
                with open(self.filter_config_file, 'r') as f:
                    config = json.load(f)
                    return config.get('filter_prefixes', default_prefixes)
            except:
                return default_prefixes
        return default_prefixes
    
    def load_config(self):
        """Load SQL config from config.json"""
        config_path = os.path.join(os.path.dirname(__file__), 'config.json')
        if os.path.exists(config_path):
            with open(config_path, 'r') as f:
                return json.load(f)
        else:
            # Return default config if not exists
            return {'sql': {'server': '', 'database': ''}}
    
    def save_filter_config(self, prefixes):
        """Save filter prefixes to config file"""
        import json
        with open(self.filter_config_file, 'w') as f:
            json.dump({'filter_prefixes': prefixes}, f, indent=2)
    
    def create_widgets(self):
        # Create Notebook for tabs
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        
        # Tab 1: Create Local DataBase
        self.tab_local = tk.Frame(self.notebook)
        self.notebook.add(self.tab_local, text="Create Local DataBase")
        self.create_local_database_widgets()
        
        # Tab 2: Working to SQL Server
        self.tab_sql = tk.Frame(self.notebook)
        self.notebook.add(self.tab_sql, text="Working to SQL Server")
        self.create_sql_server_widgets()
    
    def create_local_database_widgets(self):
        """Create widgets for Local DataBase tab"""
        # Title
        title_label = tk.Label(self.tab_local, text="ICT Library Exporter", font=("Arial", 16, "bold"))
        title_label.pack(pady=10)
        
        # BOM File Selection
        bom_frame = tk.Frame(self.tab_local)
        bom_frame.pack(pady=5, padx=10, fill="x")
        
        tk.Label(bom_frame, text="BOM File (.htm):", width=20, anchor="w").pack(side="left")
        self.bom_entry = tk.Text(bom_frame, height=3, width=50, wrap="word")
        self.bom_entry.pack(side="left", padx=5, fill="x", expand=True)
        tk.Button(bom_frame, text="Browse", command=self.select_bom_file).pack(side="left")
        
        # TestPlan File Selection
        testplan_frame = tk.Frame(self.tab_local)
        testplan_frame.pack(pady=5, padx=10, fill="x")
        
        tk.Label(testplan_frame, text="TestPlan File (.xlsx):", width=20, anchor="w").pack(side="left")
        self.testplan_entry = tk.Text(testplan_frame, height=3, width=50, wrap="word")
        self.testplan_entry.pack(side="left", padx=5, fill="x", expand=True)
        tk.Button(testplan_frame, text="Browse", command=self.select_testplan_file).pack(side="left")
        
        # Output File Selection
        output_frame = tk.Frame(self.tab_local)
        output_frame.pack(pady=5, padx=10, fill="x")
        
        tk.Label(output_frame, text="Output File (.csv):", width=20, anchor="w").pack(side="left")
        self.output_entry = tk.Text(output_frame, height=3, width=50, wrap="word")
        self.output_entry.pack(side="left", padx=5, fill="x", expand=True)
        tk.Button(output_frame, text="Browse", command=self.select_output_file).pack(side="left")
        
        # Note
        note_label = tk.Label(self.tab_local, text="Note: Leave output file empty to auto-generate 'PCBA_ICT_library.csv' in same directory as BOM", 
                            fg="gray", font=("Arial", 8))
        note_label.pack(pady=5)
        
        # Filter Suffix Display
        filter_frame = tk.Frame(self.tab_local)
        filter_frame.pack(pady=10, padx=10, fill="x")
        
        tk.Label(filter_frame, text="REFDES Filter Suffixes:", width=20, anchor="w").pack(side="left")
        self.filter_entry = tk.Text(filter_frame, height=3, width=50, wrap="word", state="disabled")
        self.filter_entry.pack(side="left", padx=5, fill="x", expand=True)
        self.update_filter_display()
        tk.Button(filter_frame, text="Edit", command=self.edit_filter_suffix).pack(side="left")
        
        # Export Button
        export_button = tk.Button(self.tab_local, text="Export", command=self.export, 
                                bg="#4CAF50", fg="white", font=("Arial", 12, "bold"), padx=20, pady=10)
        export_button.pack(pady=20)
        
        # Status Label
        self.status_label = tk.Label(self.tab_local, text="Ready", fg="blue")
        self.status_label.pack(pady=5)
    
    def create_sql_server_widgets(self):
        """Create widgets for SQL Server tab"""
        # Main frame
        main_frame = tk.Frame(self.tab_sql, padx=10, pady=10)
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # Title
        title_label = tk.Label(main_frame, text="Working to SQL Server", 
                              font=('Arial', 16, 'bold'))
        title_label.pack(pady=(0, 20))
        
        # Button frame
        button_frame = tk.Frame(main_frame)
        button_frame.pack(pady=10)
        
        # Upload Library to Server Button
        self.upload_btn = tk.Button(button_frame, text="Upload Library to Server",
                                   command=self.open_file_dialog,
                                   width=20, height=2, bg='#2196F3', fg='white')
        self.upload_btn.pack(side=tk.LEFT, padx=5)
        
        # Download Library to Local Button
        self.download_btn = tk.Button(button_frame, text="Download Library to Local",
                                      command=self.download_library,
                                      width=20, height=2, bg='#2196F3', fg='white')
        self.download_btn.pack(side=tk.LEFT, padx=5)
        
        # File info frame
        self.file_frame = tk.Frame(main_frame)
        self.file_frame.pack(pady=10, fill=tk.X)
        
        self.file_label = tk.Label(self.file_frame, text="No file selected", 
                                  fg='gray')
        self.file_label.pack()
        
        # RUN Button (hidden initially)
        self.run_btn = tk.Button(self.file_frame, text="RUN",
                                command=self.run_insert,
                                width=10, bg='#f44336', fg='white')
        
        # Log TextBox
        log_label = tk.Label(main_frame, text="Log:", font=('Arial', 10, 'bold'))
        log_label.pack(pady=(20, 5), anchor='w')
        
        self.log_text = scrolledtext.ScrolledText(main_frame, height=15, 
                                                  width=80, font=('Consolas', 9))
        self.log_text.pack(fill=tk.BOTH, expand=True)
        
        # Initial log
        self.log("Application started. Ready to use.")
    
    def update_filter_display(self):
        """Update filter display entry"""
        filter_text = ", ".join(self.filter_prefixes)
        self.filter_entry.config(state="normal")
        self.filter_entry.delete("1.0", tk.END)
        self.filter_entry.insert("1.0", filter_text)
        self.filter_entry.config(state="disabled")
    
    def edit_filter_suffix(self):
        """Open popup to edit filter suffixes"""
        popup = Toplevel(self.root)
        popup.title("Edit Filter Suffixes")
        popup.geometry("400x300")
        
        tk.Label(popup, text="Enter REFDES filter suffixes (comma-separated):", font=("Arial", 10, "bold")).pack(pady=10)
        
        text_box = tk.Text(popup, width=50, height=10)
        text_box.pack(pady=5, padx=10)
        text_box.insert("1.0", ", ".join(self.filter_prefixes))
        
        def save_filters():
            text = text_box.get("1.0", tk.END).strip()
            prefixes = [p.strip() for p in text.split(',') if p.strip()]
            if prefixes:
                self.filter_prefixes = prefixes
                self.save_filter_config(prefixes)
                self.update_filter_display()
                messagebox.showinfo("Success", "Filter suffixes updated!")
                popup.destroy()
            else:
                messagebox.showerror("Error", "Please enter at least one filter suffix")
        
        button_frame = tk.Frame(popup)
        button_frame.pack(pady=10)
        tk.Button(button_frame, text="Save", command=save_filters, bg="#4CAF50", fg="white").pack(side="left", padx=5)
        tk.Button(button_frame, text="Cancel", command=popup.destroy).pack(side="left", padx=5)
    
    def get_refdes_sheet(self, refdes, refdes_to_test_info, refdes_to_sheet):
        """Get sheet name for a REFDES from refdes_to_sheet"""
        if refdes in refdes_to_sheet:
            return refdes_to_sheet[refdes]
        elif refdes in refdes_to_test_info:
            return refdes_to_test_info[refdes].get('sheet', 'Unknown')
        return 'Unknown'
    
    def select_bom_file(self):
        file_path = filedialog.askopenfilename(
            title="Select BOM File",
            filetypes=[("HTML Files", "*.htm"), ("All Files", "*.*")]
        )
        if file_path:
            self.bom_file = file_path
            self.bom_entry.delete("1.0", tk.END)
            self.bom_entry.insert("1.0", file_path)
    
    def select_testplan_file(self):
        file_path = filedialog.askopenfilename(
            title="Select TestPlan File",
            filetypes=[("Excel Files", "*.xlsx"), ("All Files", "*.*")]
        )
        if file_path:
            self.testplan_file = file_path
            self.testplan_entry.delete("1.0", tk.END)
            self.testplan_entry.insert("1.0", file_path)
    
    def select_output_file(self):
        file_path = filedialog.asksaveasfilename(
            title="Select Output File",
            defaultextension=".csv",
            filetypes=[("CSV Files", "*.csv"), ("All Files", "*.*")]
        )
        if file_path:
            self.output_file = file_path
            self.output_entry.delete("1.0", tk.END)
            self.output_entry.insert("1.0", file_path)
    
    def export(self):
        """Export ICT Library CSV"""
        if not self.bom_file:
            messagebox.showerror("Error", "Please select BOM file")
            return
        
        if not self.testplan_file:
            messagebox.showerror("Error", "Please select TestPlan file")
            return
        
        # Auto-generate output file if not selected
        if not self.output_file:
            bom_dir = os.path.dirname(self.bom_file)
            output_name = "PCBA_ICT_library.csv"
            self.output_file = os.path.join(bom_dir, output_name)
            self.output_entry.delete("1.0", tk.END)
            self.output_entry.insert("1.0", self.output_file)
        
        self.status_label.config(text="Processing...", fg="orange")
        try:
            self.root.update()
        except:
            pass
        
        try:
            # Read existing CSV if exists
            existing_data = {}
            if os.path.exists(self.output_file):
                existing_data = self.read_existing_csv(self.output_file)
            
            # Parse BOM
            try:
                self.status_label.config(text="Parsing BOM...", fg="orange")
                self.root.update()
            except:
                pass
            mpn_to_refdes, all_refdes_to_mpn = self.parse_bom_htm(self.bom_file)
            
            # Parse TestPlan
            try:
                self.status_label.config(text="Parsing TestPlan...", fg="orange")
                self.root.update()
            except:
                pass
            
            # Detect format and get REFDES list
            xl = pd.ExcelFile(self.testplan_file)
            sheet_names_lower = [s.lower() for s in xl.sheet_names]
            
            # Check if new format (has "Testplan" sheet - case-insensitive)
            if 'testplan' in sheet_names_lower:
                format_type = 'NEW'
                testplan_sheet = xl.sheet_names[sheet_names_lower.index('testplan')]
                sheets_processed = [testplan_sheet]
                refdes_to_test_info, filtered_refdes, refdes_to_sheet = self.parse_testplan_excel_new_format(self.testplan_file, testplan_sheet)
            # Check if NEW2 format (has IC, Connector & Switch, Crystal, LED, Others sheets)
            elif any(sheet in sheet_names_lower for sheet in ['ic', 'connector & switch', 'crystal', 'led', 'others']):
                format_type = 'NEW2'
                try:
                    self.status_label.config(text="Creating Testplan_Combine sheet...", fg="orange")
                    self.root.update()
                except:
                    pass
                
                # Parse from 5 sheets to get original sheet names
                refdes_to_test_info_new2, filtered_refdes, refdes_to_sheet_new2, sheets_processed = self.parse_testplan_excel_new2_format(self.testplan_file)
                
                # Create Testplan_Combine sheet from 5 sheets
                self.create_testplan_combine_sheet_new2_format(self.testplan_file, self.bom_file)
                
                # Now parse from Testplan_Combine sheet (NEW format)
                xl = pd.ExcelFile(self.testplan_file)
                sheet_names_lower = [s.lower() for s in xl.sheet_names]
                if 'testplan_combine' in sheet_names_lower:
                    format_type = 'NEW (from NEW2)'
                    testplan_sheet = xl.sheet_names[sheet_names_lower.index('testplan_combine')]
                    sheets_processed = [testplan_sheet]
                    refdes_to_test_info, filtered_refdes, refdes_to_sheet = self.parse_testplan_excel_new_format(self.testplan_file, testplan_sheet)
                    
                    # Merge original sheet names from NEW2 format
                    for refdes, original_sheet in refdes_to_sheet_new2.items():
                        if refdes in refdes_to_test_info:
                            refdes_to_test_info[refdes]['original_sheet'] = original_sheet
                else:
                    # Should not happen, but fallback to NEW2 format parsing
                    refdes_to_test_info = refdes_to_test_info_new2
                    refdes_to_sheet = refdes_to_sheet_new2
            else:
                # OLD format: create Testplan_Combine sheet first
                format_type = 'OLD'
                try:
                    self.status_label.config(text="Creating Testplan_Combine sheet...", fg="orange")
                    self.root.update()
                except:
                    pass
                
                # Parse from 3 sheets to get original sheet names
                refdes_to_sheet_old = self._get_original_sheet_from_old_format(self.testplan_file)
                
                # Create Testplan_Combine sheet from 3 sheets
                self.create_testplan_combine_sheet(self.testplan_file, self.bom_file)
                
                # Now parse from Testplan_Combine sheet (NEW format)
                xl = pd.ExcelFile(self.testplan_file)
                sheet_names_lower = [s.lower() for s in xl.sheet_names]
                if 'testplan_combine' in sheet_names_lower:
                    format_type = 'NEW (from OLD)'
                    testplan_sheet = xl.sheet_names[sheet_names_lower.index('testplan_combine')]
                    sheets_processed = [testplan_sheet]
                    refdes_to_test_info, filtered_refdes, refdes_to_sheet = self.parse_testplan_excel_new_format(self.testplan_file, testplan_sheet)
                    
                    # Merge original sheet names from OLD format
                    for refdes, original_sheet in refdes_to_sheet_old.items():
                        if refdes in refdes_to_test_info:
                            refdes_to_test_info[refdes]['original_sheet'] = original_sheet
                else:
                    # Should not happen, but fallback to OLD format parsing
                    sheets_processed = []
                    refdes_to_test_info, refdes_to_sheet, filtered_refdes = self.parse_testplan_excel(self.testplan_file, sheets_processed)
            
            testplan_filtered_refdes = []  # Not used anymore
            
            # Compare REFDES lists
            bom_refdes_list = list(all_refdes_to_mpn.keys())
            testplan_refdes_list = list(refdes_to_test_info.keys())
            
            # Filter REFDES by prefix BEFORE comparing
            # For prefix "L": only filter if REFDES is exactly "L" + number (e.g., "L1", "L2", not "LED38")
            # For other prefixes: filter if starts with prefix
            def should_filter(refdes, prefixes):
                for prefix in prefixes:
                    if refdes.startswith(prefix):
                        # Special handling for "L" prefix
                        if prefix == "L":
                            suffix = refdes[len(prefix):]
                            # Filter only if suffix is empty or starts with a number
                            if not suffix or suffix[0].isdigit():
                                return True
                        else:
                            # For other prefixes, filter if starts with prefix
                            return True
                return False
            
            bom_refdes_filtered = [r for r in bom_refdes_list if should_filter(r, self.filter_prefixes)]
            bom_refdes_not_filtered = [r for r in bom_refdes_list if not should_filter(r, self.filter_prefixes)]
            
            testplan_refdes_filtered = [r for r in testplan_refdes_list if should_filter(r, self.filter_prefixes)]
            testplan_refdes_not_filtered = [r for r in testplan_refdes_list if not should_filter(r, self.filter_prefixes)]
            
            # Compare only NOT filtered REFDES
            matching_refdes = set(bom_refdes_not_filtered).intersection(set(testplan_refdes_not_filtered))
            bom_only_refdes = set(bom_refdes_not_filtered) - set(testplan_refdes_not_filtered)
            testplan_only_refdes = set(testplan_refdes_not_filtered) - set(bom_refdes_not_filtered)
            
            # Extract project name from BOM.htm file name
            bom_filename = os.path.basename(self.bom_file)
            project_name = os.path.splitext(bom_filename)[0]  # Remove .htm extension
            
            # Create CSV rows from matching REFDES (only not filtered)
            # Group by MPN, remove duplicate REFDES, merge test steps
            new_rows = []
            for mpn in mpn_to_refdes.keys():
                # Only use REFDES that are in matching_refdes (not filtered)
                matching_refdes_for_mpn = [r for r in mpn_to_refdes[mpn] if r in matching_refdes]
                if matching_refdes_for_mpn:
                    # Merge test info from all matching REFDES
                    test_infos = [refdes_to_test_info[r] for r in matching_refdes_for_mpn if r in refdes_to_test_info]
                    row = self.create_row_from_test_infos(mpn, test_infos, project_name)
                    new_rows.append(row)
            
            # Handle duplicates
            final_rows = self.handle_duplicates(new_rows, existing_data, self.output_file)
            try:
                self.status_label.config(text="Creating CSV...", fg="orange")
                self.root.update()
            except:
                pass
            
            # Check for MPNs without test steps (only from new_rows - file đang xử lý)
            no_test_step_mpns = []
            for row in new_rows:
                has_test_step = any([
                    row.get('Test_A', '').strip(),
                    row.get('Test_B', '').strip(),
                    row.get('Test_C', '').strip(),
                    row.get('Test_D', '').strip(),
                    row.get('Test_E', '').strip()
                ])
                if not has_test_step:
                    # Only add if MPN has REFDES in matching_refdes (not all filtered)
                    mpn = row['MPN']
                    if mpn in mpn_to_refdes:
                        matching_refdes_for_mpn = [r for r in mpn_to_refdes[mpn] if r in matching_refdes]
                        if matching_refdes_for_mpn:
                            no_test_step_mpns.append(mpn)
            
            if no_test_step_mpns:
                warning_msg = f"The following MPNs have no test steps:\n\n"
                warning_msg += "\n".join(no_test_step_mpns)  # Show all
                warning_msg += f"\n\nTotal: {len(no_test_step_mpns)} MPNs"
                warning_msg += "\n\nDo you want to continue?"
                
                # Write warning to log file
                log_file = os.path.join(os.path.dirname(self.output_file), "ict_library_log.txt")
                with open(log_file, 'w', encoding='utf-8') as f:
                    f.write(f"Warning: MPNs without test steps\n\n")
                    f.write(f"The following MPNs have no test steps:\n\n")
                    f.write("\n".join(no_test_step_mpns))
                    f.write(f"\n\nTotal: {len(no_test_step_mpns)} MPNs\n")
                
                # Show scrollable warning popup
                response = self.show_warning_with_yes_no("Warning: No Test Steps", warning_msg)
                if not response:
                    self.status_label.config(text="Cancelled", fg="orange")
                    return
            
            # Write to CSV
            try:
                self.status_label.config(text="Writing CSV...", fg="orange")
                self.root.update()
            except:
                pass
            self.write_csv(final_rows, self.output_file)
            
            try:
                self.status_label.config(text=f"Success! Total {len(final_rows)} rows", fg="green")
            except:
                pass
            
            # Create detailed success popup
            success_msg = f"Exported {len(final_rows)} rows to:\n{self.output_file}\n\n"
            success_msg += f"TestPlan Format: {format_type}\n"
            success_msg += f"Excel Sheets Processed: {', '.join(sheets_processed)}\n\n"
            
            # Matching status
            success_msg += f"REFDES Matching Status:\n"
            success_msg += f"  Total REFDES in BOM: {len(bom_refdes_list)}\n"
            success_msg += f"  Total REFDES in TestPlan: {len(testplan_refdes_list)}\n"
            success_msg += f"  Matched REFDES: {len(matching_refdes)}\n"
            
            # Calculate unique MPNs from matching REFDES (only from mpn_to_refdes)
            # Calculate unique MPNs from matching REFDES (only from mpn_to_refdes)
            matching_mpns = set()
            for refdes in matching_refdes:
                # Check if this REFDES is in any MPN's REFDES list
                for mpn, refdes_list in mpn_to_refdes.items():
                    if refdes in refdes_list:
                        matching_mpns.add(mpn)
                        break
            success_msg += f"  MPN matching (Unique): {len(matching_mpns)}\n\n"
            
            # MPN-REFDES-Sheet-TestStep details (grouped by MPN) - moved to end
            mpn_refdes_sheet_details = []
            for idx, mpn in enumerate(sorted(matching_mpns), 1):
                matching_refdes_for_mpn = [r for r in mpn_to_refdes[mpn] if r in matching_refdes]
                
                # Collect all REFDES
                refdes_list = sorted(matching_refdes_for_mpn)
                refdes_str = ', '.join(refdes_list)
                
                # Collect all unique sheets
                sheets_set = set()
                for refdes in matching_refdes_for_mpn:
                    if refdes in refdes_to_test_info:
                        test_info = refdes_to_test_info[refdes]
                        # Use original_sheet if available (for NEW2 format), otherwise use sheet
                        sheet = test_info.get('original_sheet', test_info.get('sheet', 'Unknown'))
                        sheets_set.add(sheet)
                sheets_str = ', '.join(sorted(sheets_set))
                
                # Collect all unique test steps
                test_steps_set = set()
                for refdes in matching_refdes_for_mpn:
                    if refdes in refdes_to_test_info:
                        test_info = refdes_to_test_info[refdes]
                        test_steps = test_info.get('Test_Steps', [])
                        test_steps_set.update(test_steps)
                test_steps_str = ', '.join(sorted(test_steps_set)) if test_steps_set else 'No test steps'
                
                mpn_refdes_sheet_details.append(f"{idx}. {mpn} - {refdes_str} - {sheets_str} - {test_steps_str}")
            
            # Calculate REFDES Filter (before using it)
            all_filtered_refdes_set = set(bom_refdes_filtered + testplan_refdes_filtered)
            all_filtered_refdes = list(all_filtered_refdes_set)
            success_msg += f"  REFDES Filtered: {len(all_filtered_refdes)}\n\n"
            
            # BOM REFDES not in TestPlan (not filtered)
            if bom_only_refdes:
                from collections import defaultdict
                bom_not_in_testplan_by_prefix = defaultdict(list)
                for refdes in bom_only_refdes:
                    mpn = all_refdes_to_mpn.get(refdes, 'Unknown')
                    prefix = ''
                    for char in refdes:
                        if char.isalpha() or char == '_':
                            prefix += char
                        else:
                            break
                    if prefix:
                        bom_not_in_testplan_by_prefix[prefix].append(f"{mpn} - {refdes}")
                    else:
                        bom_not_in_testplan_by_prefix['Other'].append(f"{mpn} - {refdes}")
                
                success_msg += f"MPN-REFDES in BOM but NOT in TestPlan ({len(bom_only_refdes)}):\n"
                for prefix in sorted(bom_not_in_testplan_by_prefix.keys()):
                    refdes_list = bom_not_in_testplan_by_prefix[prefix]
                    success_msg += f"  - {prefix}*: {', '.join(refdes_list)}\n"
                success_msg += "\n"
            
            # TestPlan REFDES not in BOM (not filtered)
            if testplan_only_refdes:
                from collections import defaultdict
                testplan_not_in_bom_by_prefix = defaultdict(list)
                for refdes in testplan_only_refdes:
                    prefix = ''
                    for char in refdes:
                        if char.isalpha() or char == '_':
                            prefix += char
                        else:
                            break
                    if prefix:
                        testplan_not_in_bom_by_prefix[prefix].append(refdes)
                    else:
                        testplan_not_in_bom_by_prefix['Other'].append(refdes)
                
                success_msg += f"REFDES in TestPlan but NOT in BOM ({len(testplan_only_refdes)}):\n"
                for prefix in sorted(testplan_not_in_bom_by_prefix.keys()):
                    refdes_list = testplan_not_in_bom_by_prefix[prefix]
                    success_msg += f"  - {prefix}*: {', '.join(refdes_list)}\n"
                success_msg += "\n"
            
            # REFDES Filtered (split into matching and mismatching)
            # Matching filtered REFDES (in both BOM and TestPlan)
            matching_filtered_refdes = set(bom_refdes_filtered).intersection(set(testplan_refdes_filtered))
            
            # Mismatching filtered REFDES (only in one file)
            mismatching_filtered_refdes = (set(bom_refdes_filtered) - set(testplan_refdes_filtered)) | (set(testplan_refdes_filtered) - set(bom_refdes_filtered))
            
            # Always show both sections
            from collections import defaultdict
            
            # Matching REFDES Filtered
            matching_filtered_by_prefix = defaultdict(list)
            for refdes in matching_filtered_refdes:
                prefix = ''
                for char in refdes:
                    if char.isalpha() or char == '_':
                        prefix += char
                    else:
                        break
                if prefix:
                    matching_filtered_by_prefix[prefix].append(refdes)
                else:
                    matching_filtered_by_prefix['Other'].append(refdes)
            
            # For popup: show only first 5
            success_msg += f"Matching REFDES Filtered ({len(matching_filtered_refdes)}):\n"
            for prefix in sorted(matching_filtered_by_prefix.keys()):
                refdes_list = matching_filtered_by_prefix[prefix]
                display_list = refdes_list[:5]
                if len(refdes_list) > 5:
                    display_str = ', '.join(display_list) + f" ... and {len(refdes_list) - 5} more"
                else:
                    display_str = ', '.join(display_list)
                success_msg += f"  - {prefix}*: {display_str}\n"
            success_msg += "\n"
            
            # Mismatching REFDES Filtered
            mismatching_filtered_by_prefix = defaultdict(list)
            for refdes in mismatching_filtered_refdes:
                prefix = ''
                for char in refdes:
                    if char.isalpha() or char == '_':
                        prefix += char
                    else:
                        break
                if prefix:
                    mismatching_filtered_by_prefix[prefix].append(refdes)
                else:
                    mismatching_filtered_by_prefix['Other'].append(refdes)
            
            # For popup: show only first 5
            success_msg += f"Mismatching REFDES Filtered ({len(mismatching_filtered_refdes)}):\n"
            for prefix in sorted(mismatching_filtered_by_prefix.keys()):
                refdes_list = mismatching_filtered_by_prefix[prefix]
                display_list = refdes_list[:5]
                if len(refdes_list) > 5:
                    display_str = ', '.join(display_list) + f" ... and {len(refdes_list) - 5} more"
                else:
                    display_str = ', '.join(display_list)
                success_msg += f"  - {prefix}*: {display_str}\n"
            
            # MPNs without test steps - moved to end
            mpns_no_test_steps_details = []
            for idx, mpn in enumerate(no_test_step_mpns, 1):
                # Get all REFDES from BOM for this MPN
                all_refdes_for_mpn = mpn_to_refdes.get(mpn, [])
                
                # Get matching REFDES (in TestPlan)
                matching_refdes_for_mpn = [r for r in all_refdes_for_mpn if r in matching_refdes]
                
                # Get REFDES not in TestPlan
                not_in_testplan_refdes = [r for r in all_refdes_for_mpn if r not in matching_refdes]
                
                # Collect all REFDES
                refdes_list = sorted(all_refdes_for_mpn)
                refdes_str = ', '.join(refdes_list) if refdes_list else 'No REFDES'
                
                # Collect all unique sheets (only from matching REFDES)
                sheets_set = set()
                for refdes in matching_refdes_for_mpn:
                    if refdes in refdes_to_test_info:
                        test_info = refdes_to_test_info[refdes]
                        # Use original_sheet if available (for NEW2 format), otherwise use sheet
                        sheet = test_info.get('original_sheet', test_info.get('sheet', 'Unknown'))
                        sheets_set.add(sheet)
                
                # If no matching REFDES, mark as "Not in TestPlan"
                if not sheets_set and not_in_testplan_refdes:
                    sheets_str = 'Not in TestPlan'
                else:
                    sheets_str = ', '.join(sorted(sheets_set)) if sheets_set else 'No sheet'
                
                # Collect all unique test steps (only from matching REFDES)
                test_steps_set = set()
                for refdes in matching_refdes_for_mpn:
                    if refdes in refdes_to_test_info:
                        test_info = refdes_to_test_info[refdes]
                        test_steps = test_info.get('Test_Steps', [])
                        test_steps_set.update(test_steps)
                test_steps_str = ', '.join(sorted(test_steps_set)) if test_steps_set else 'No test steps'
                
                mpns_no_test_steps_details.append(f"{idx}. {mpn} - {refdes_str} - {sheets_str} - {test_steps_str}")
            
            # Create log message with full details
            log_msg = success_msg
            
            # Replace filtered sections in log with full lists
            if matching_filtered_refdes:
                from collections import defaultdict
                matching_filtered_by_prefix = defaultdict(list)
                for refdes in matching_filtered_refdes:
                    prefix = ''
                    for char in refdes:
                        if char.isalpha() or char == '_':
                            prefix += char
                        else:
                            break
                    if prefix:
                        matching_filtered_by_prefix[prefix].append(refdes)
                    else:
                        matching_filtered_by_prefix['Other'].append(refdes)
                
                # Find and replace the matching filtered section in log
                log_start = log_msg.find("Matching REFDES Filtered")
                if log_start != -1:
                    log_end = log_msg.find("\n\n", log_start)
                    if log_end != -1:
                        log_section = f"Matching REFDES Filtered ({len(matching_filtered_refdes)}):\n"
                        for prefix in sorted(matching_filtered_by_prefix.keys()):
                            refdes_list = matching_filtered_by_prefix[prefix]
                            log_section += f"  - {prefix}*: {', '.join(refdes_list)}\n"
                        log_msg = log_msg[:log_start] + log_section + log_msg[log_end:]
            
            if mismatching_filtered_refdes:
                from collections import defaultdict
                mismatching_filtered_by_prefix = defaultdict(list)
                for refdes in mismatching_filtered_refdes:
                    prefix = ''
                    for char in refdes:
                        if char.isalpha() or char == '_':
                            prefix += char
                        else:
                            break
                    if prefix:
                        mismatching_filtered_by_prefix[prefix].append(refdes)
                    else:
                        mismatching_filtered_by_prefix['Other'].append(refdes)
                
                # Find and replace the mismatching filtered section in log
                log_start = log_msg.find("Mismatching REFDES Filtered")
                if log_start != -1:
                    log_end = log_msg.find("\n\n", log_start)
                    if log_end != -1:
                        log_section = f"Mismatching REFDES Filtered ({len(mismatching_filtered_refdes)}):\n"
                        for prefix in sorted(mismatching_filtered_by_prefix.keys()):
                            refdes_list = mismatching_filtered_by_prefix[prefix]
                            log_section += f"  - {prefix}*: {', '.join(refdes_list)}\n"
                        log_msg = log_msg[:log_start] + log_section + log_msg[log_end:]
            
            # Add MPN-REFDES-Sheet-TestStep Details to end of log
            if mpn_refdes_sheet_details:
                log_msg += "\n\nMPN-REFDES-Sheet-TestStep Details:\n"
                log_msg += "\n".join(mpn_refdes_sheet_details)
            
            # Add MPNs without test steps to end of log
            if mpns_no_test_steps_details:
                log_msg += "\n\nMPNs without test steps:\n"
                log_msg += "\n".join(mpns_no_test_steps_details)
            
            # Write to log file
            log_file = os.path.join(os.path.dirname(self.output_file), "ict_library_log.txt")
            with open(log_file, 'w', encoding='utf-8') as f:
                f.write(log_msg)
            
            # Add MPN-REFDES-Sheet-TestStep Details to success_msg (popup)
            if mpn_refdes_sheet_details:
                success_msg += "\n\nMPN-REFDES-Sheet-TestStep Details:\n"
                success_msg += "\n".join(mpn_refdes_sheet_details)
            
            # Add MPNs without test steps to success_msg (popup)
            if mpns_no_test_steps_details:
                success_msg += "\n\nMPNs without test steps:\n"
                success_msg += "\n".join(mpns_no_test_steps_details)
            
            success_msg += f"\nLog saved to: {log_file}"
            
            # Show scrollable success popup
            self.show_scrollable_message("Success", success_msg)
            
        except Exception as e:
            try:
                self.status_label.config(text=f"Error: {str(e)}", fg="red")
            except:
                pass
            self.show_scrollable_message("Error", f"Failed to export:\n{str(e)}")
    
    def read_existing_csv(self, csv_file):
        """Read existing CSV and return dict {MPN: row_data}"""
        existing_data = {}
        if not os.path.exists(csv_file):
            return existing_data
        
        try:
            with open(csv_file, 'r', encoding='utf-8') as f:
                reader = csv.DictReader(f)
                for row in reader:
                    mpn = row.get('MPN', '').strip()
                    if mpn:
                        existing_data[mpn] = row
        except Exception as e:
            pass
        
        return existing_data
    
    def handle_duplicates(self, new_rows, existing_data, output_file):
        """Handle duplicate MPNs between new and existing data"""
        final_rows = []
        duplicate_choices = {}  # Store user choices for duplicates
        update_all_duplicates = False  # Flag to update all duplicates with new data
        keep_all_duplicates = False  # Flag to keep all duplicates with old data
        merge_all_duplicates = False  # Flag to merge all duplicates
        
        # Count total duplicates first
        total_duplicates = 0
        for new_row in new_rows:
            mpn = new_row['MPN']
            if mpn in existing_data:
                old_row = existing_data[mpn]
                if not self.rows_are_identical(old_row, new_row):
                    total_duplicates += 1
        
        reviewed_count = 0
        
        for new_row in new_rows:
            mpn = new_row['MPN']
            
            if mpn in existing_data:
                # Duplicate found
                old_row = existing_data[mpn]
                
                # Check if old and new are identical
                if self.rows_are_identical(old_row, new_row):
                    # Same data, keep old without asking
                    final_rows.append(old_row)
                    continue
                
                # If update_all_duplicates is True, update all without asking
                if update_all_duplicates:
                    final_rows.append(new_row)
                    existing_data[mpn] = new_row
                    continue
                
                # If keep_all_duplicates is True, keep all old without asking
                if keep_all_duplicates:
                    final_rows.append(old_row)
                    continue
                
                # If merge_all_duplicates is True, merge all without asking
                if merge_all_duplicates:
                    merged_row = self.merge_rows(old_row, new_row)
                    final_rows.append(merged_row)
                    existing_data[mpn] = merged_row
                    continue
                
                if mpn not in duplicate_choices:
                    # Show popup for user to choose
                    remaining = total_duplicates - reviewed_count
                    choice = self.show_duplicate_popup(mpn, old_row, new_row, remaining)
                    duplicate_choices[mpn] = choice
                    reviewed_count += 1
                    
                    # If user chose "update_new_all", set flag to update all remaining duplicates
                    if choice == 'update_new_all':
                        update_all_duplicates = True
                        continue
                    
                    # If user chose "keep_old_all", set flag to keep all remaining duplicates
                    if choice == 'keep_old_all':
                        keep_all_duplicates = True
                        continue
                    
                    # If user chose "merge_all", set flag to merge all remaining duplicates
                    if choice == 'merge_all':
                        merge_all_duplicates = True
                        continue
                
                choice = duplicate_choices[mpn]
                
                if choice == 'keep_old':
                    # Keep existing, skip new
                    final_rows.append(old_row)
                elif choice == 'update_new':
                    # Use new data
                    final_rows.append(new_row)
                    existing_data[mpn] = new_row  # Update existing_data
                elif choice == 'merge':
                    # Merge test steps from both
                    merged_row = self.merge_rows(old_row, new_row)
                    final_rows.append(merged_row)
                    existing_data[mpn] = merged_row  # Update existing_data
            else:
                # No duplicate, add new
                final_rows.append(new_row)
                existing_data[mpn] = new_row  # Add to existing_data
        
        # Add existing rows that are not in new data
        for mpn, row in existing_data.items():
            if mpn not in [r['MPN'] for r in new_rows]:
                final_rows.append(row)
        
        # Write CSV after processing all duplicates
        self.write_csv(list(existing_data.values()), output_file)
        
        return final_rows
    
    def show_scrollable_message(self, title, message):
        """Show a scrollable message dialog"""
        popup = Toplevel(self.root)
        popup.title(title)
        popup.geometry("800x600")
        
        # Create scrollable text
        text_widget = scrolledtext.ScrolledText(popup, wrap=tk.WORD, width=100, height=30)
        text_widget.pack(padx=20, pady=20, fill=tk.BOTH, expand=True)
        
        # Insert message
        text_widget.insert(tk.END, message)
        text_widget.config(state='disabled')
        
        # OK button
        ok_button = tk.Button(popup, text="OK", command=popup.destroy, width=10)
        ok_button.pack(pady=10)
    
    def show_warning_with_yes_no(self, title, message):
        """Show a scrollable warning dialog with Yes/No buttons"""
        popup = Toplevel(self.root)
        popup.title(title)
        popup.geometry("800x600")
        
        # Create scrollable text
        text_widget = scrolledtext.ScrolledText(popup, wrap=tk.WORD, width=100, height=30)
        text_widget.pack(padx=20, pady=20, fill=tk.BOTH, expand=True)
        
        # Insert message
        text_widget.insert(tk.END, message)
        text_widget.config(state='disabled')
        
        # Button frame
        button_frame = tk.Frame(popup)
        button_frame.pack(pady=10)
        
        # Yes/No buttons
        result = [False]  # Use list to allow modification in nested function
        
        def on_yes():
            result[0] = True
            popup.destroy()
        
        def on_no():
            result[0] = False
            popup.destroy()
        
        yes_button = tk.Button(button_frame, text="Yes", command=on_yes, width=10)
        yes_button.pack(side=tk.LEFT, padx=5)
        
        no_button = tk.Button(button_frame, text="No", command=on_no, width=10)
        no_button.pack(side=tk.LEFT, padx=5)
        
        # Wait for popup to close
        popup.wait_window()
        return result[0]
    
    def rows_are_identical(self, row1, row2):
        """Check if two rows are identical (excluding Project field)"""
        # Compare all fields except Project
        fields_to_compare = ['MPN', 'Total_Pin', 'Mandatory_Accessible_Pin', 'Reverse_1', 'Reverse_2',
                           'Test_A', 'Test_B', 'Test_C', 'Test_D', 'Test_E', 'Remark']

        for field in fields_to_compare:
            val1 = self.normalize_test_step(str(row1.get(field, '')).strip())
            val2 = self.normalize_test_step(str(row2.get(field, '')).strip())

            # Consider empty strings as equal
            if not val1 and not val2:
                continue

            if val1 != val2:
                return False

        return True
    
    def show_duplicate_popup(self, mpn, old_row, new_row, remaining=0):
        """Show popup for user to choose action for duplicate MPN"""
        popup = Toplevel(self.root)
        popup.title(f"Duplicate MPN: {mpn} ({remaining} remaining)")
        popup.geometry("600x500")
        
        # Make popup modal
        popup.transient(self.root)
        popup.grab_set()
        
        # Title
        tk.Label(popup, text=f"Duplicate MPN Found: {mpn}", font=("Arial", 12, "bold"), fg="red").pack(pady=10)
        if remaining > 0:
            tk.Label(popup, text=f"Remaining duplicates to review: {remaining}", font=("Arial", 10), fg="blue").pack(pady=5)
        
        # Compare fields to identify differences
        fields_to_compare = ['MPN', 'Total_Pin', 'Mandatory_Accessible_Pin', 'Reverse_1', 'Reverse_2',
                           'Test_A', 'Test_B', 'Test_C', 'Test_D', 'Test_E', 'Remark']
        diff_fields = []

        for field in fields_to_compare:
            val1 = self.normalize_test_step(str(old_row.get(field, '')).strip())
            val2 = self.normalize_test_step(str(new_row.get(field, '')).strip())

            if not val1 and not val2:
                continue

            if val1 != val2:
                diff_fields.append(field)
        
        # Old data
        tk.Label(popup, text="Existing Data:", font=("Arial", 10, "bold")).pack(pady=5)
        old_text = tk.Text(popup, height=7, width=70)
        old_text.pack(pady=5)
        
        for field in ['MPN', 'Total_Pin', 'Mandatory_Accessible_Pin', 'Reverse_1', 'Reverse_2',
                     'Test_A', 'Test_B', 'Test_C', 'Test_D', 'Test_E', 'Remark']:
            val = old_row.get(field, '')
            field_label = f"{field}: {val}\n"
            
            # Highlight in red if field is different
            if field in diff_fields:
                old_text.insert(tk.END, field_label, 'red')
            else:
                old_text.insert(tk.END, field_label)
        
        old_text.config(state='disabled')
        
        # New data
        tk.Label(popup, text="New Data:", font=("Arial", 10, "bold")).pack(pady=5)
        new_text = tk.Text(popup, height=7, width=70)
        new_text.pack(pady=5)
        
        for field in ['MPN', 'Total_Pin', 'Mandatory_Accessible_Pin', 'Reverse_1', 'Reverse_2',
                     'Test_A', 'Test_B', 'Test_C', 'Test_D', 'Test_E', 'Remark']:
            val = new_row.get(field, '')
            field_label = f"{field}: {val}\n"
            
            # Highlight in red if field is different
            if field in diff_fields:
                new_text.insert(tk.END, field_label, 'red')
            else:
                new_text.insert(tk.END, field_label)
        
        new_text.config(state='disabled')
        
        # Show what changed
        if diff_fields:
            changed_fields = ', '.join(diff_fields)
            tk.Label(popup, text=f"Changed fields: {changed_fields}", font=("Arial", 9), fg="blue").pack(pady=5)
        
        # Buttons
        button_frame = tk.Frame(popup)
        button_frame.pack(pady=10)
        
        choice = {'value': 'keep_old'}  # Default
        
        def set_keep_old():
            choice['value'] = 'keep_old'
            popup.destroy()
        
        def set_update_new():
            choice['value'] = 'update_new'
            popup.destroy()
        
        def set_merge():
            choice['value'] = 'merge'
            popup.destroy()
        
        def set_update_new_all():
            choice['value'] = 'update_new_all'
            popup.destroy()
        
        def set_keep_old_all():
            choice['value'] = 'keep_old_all'
            popup.destroy()
        
        def set_merge_all():
            choice['value'] = 'merge_all'
            popup.destroy()
        
        tk.Button(button_frame, text="Keep Old", command=set_keep_old, bg="#FF9800", fg="white", width=15).pack(side="left", padx=5)
        tk.Button(button_frame, text="Update New", command=set_update_new, bg="#2196F3", fg="white", width=15).pack(side="left", padx=5)
        tk.Button(button_frame, text="Update Both (Merge)", command=set_merge, bg="#4CAF50", fg="white", width=20).pack(side="left", padx=5)
        
        # Second row for ALL buttons
        button_frame2 = tk.Frame(popup)
        button_frame2.pack(pady=5)
        
        tk.Button(button_frame2, text="Keep Old ALL", command=set_keep_old_all, bg="#9C27B0", fg="white", width=15).pack(side="left", padx=5)
        tk.Button(button_frame2, text="Update New ALL", command=set_update_new_all, bg="#E91E63", fg="white", width=15).pack(side="left", padx=5)
        tk.Button(button_frame2, text="Update Both (Merge) ALL", command=set_merge_all, bg="#00BCD4", fg="white", width=20).pack(side="left", padx=5)
        
        # Wait for popup to close
        popup.wait_window(popup)
        
        # Release grab
        popup.grab_release()
        
        return choice['value']
    
    def normalize_test_step(self, test_step):
        """Normalize test step for comparison:
        - Convert to lowercase
        - Remove all spaces
        """
        if not test_step:
            return ""
        # Convert to string first, then normalize
        return str(test_step).lower().replace(" ", "")

    def merge_rows(self, old_row, new_row):
        """Merge test steps from old and new rows"""
        merged = old_row.copy()
        
        # Collect all test steps
        test_steps = []
        seen_tests = set()
        
        for test_col in ['Test_A', 'Test_B', 'Test_C', 'Test_D', 'Test_E']:
            old_test = old_row.get(test_col, '').strip()
            new_test = new_row.get(test_col, '').strip()
            
            # Normalize for duplicate check
            old_test_normalized = self.normalize_test_step(old_test)
            new_test_normalized = self.normalize_test_step(new_test)
            
            if old_test and old_test_normalized not in seen_tests:
                test_steps.append(old_test)
                seen_tests.add(old_test_normalized)
            
            if new_test and new_test_normalized not in seen_tests:
                test_steps.append(new_test)
                seen_tests.add(new_test_normalized)
        
        # Update merged row
        merged['Test_A'] = test_steps[0] if len(test_steps) > 0 else ''
        merged['Test_B'] = test_steps[1] if len(test_steps) > 1 else ''
        merged['Test_C'] = test_steps[2] if len(test_steps) > 2 else ''
        merged['Test_D'] = test_steps[3] if len(test_steps) > 3 else ''
        merged['Test_E'] = test_steps[4] if len(test_steps) > 4 else ''
        
        # Use max Total_Pin
        try:
            old_pin = int(old_row.get('Total_Pin', 0)) if old_row.get('Total_Pin') else 0
            new_pin = int(new_row.get('Total_Pin', 0)) if new_row.get('Total_Pin') else 0
            merged['Total_Pin'] = max(old_pin, new_pin)
        except:
            pass
        
        return merged
    
    def write_csv(self, rows, output_file):
        """Write rows to CSV file"""
        headers = ['MPN', 'Total_Pin', 'Mandatory_Accessible_Pin', 'Reverse_1', 'Reverse_2', 
                   'Test_A', 'Test_B', 'Test_C', 'Test_D', 'Test_E', 'Remark', 'Project']
        
        # Sort by MPN
        rows.sort(key=lambda x: x['MPN'])
        
        with open(output_file, 'w', newline='', encoding='utf-8') as f:
            writer = csv.DictWriter(f, fieldnames=headers)
            writer.writeheader()
            writer.writerows(rows)
    
    def parse_bom_htm(self, bom_file_path):
        """Parse BOM.htm to get all REFDES and MPN mapping (no electronic value filtering)"""
        with open(bom_file_path, 'r', encoding='utf-8') as f:
            html_content = f.read()
        
        soup = BeautifulSoup(html_content, 'html.parser')
        table = soup.find('table')
        
        if not table:
            raise Exception("Table not found in BOM.htm file")
        
        headers = []
        header_row = table.find('tr')
        if header_row:
            for th in header_row.find_all('td'):
                headers.append(th.get_text().strip())
        
        comp_value_idx = headers.index('COMP_VALUE') if 'COMP_VALUE' in headers else None
        refdes_idx = headers.index('REFDES') if 'REFDES' in headers else None
        
        if comp_value_idx is None or refdes_idx is None:
            raise Exception("COMP_VALUE or REFDES column not found")
        
        # Store all REFDES and MPN mapping
        all_refdes_to_mpn = {}  # {REFDES: MPN}
        mpn_to_refdes = {}  # {MPN: [REFDES]}
        rows = table.find_all('tr')[1:]
        
        for row in rows:
            cells = row.find_all('td')
            if len(cells) > max(comp_value_idx, refdes_idx):
                comp_value = cells[comp_value_idx].get_text().strip()
                refdes = cells[refdes_idx].get_text().strip()
                
                if refdes and refdes != 'nan':
                    # Store mapping for all REFDES
                    all_refdes_to_mpn[refdes] = comp_value
                    
                    # Add to mpn_to_refdes (no electronic value filtering)
                    if comp_value:
                        if comp_value not in mpn_to_refdes:
                            mpn_to_refdes[comp_value] = []
                        mpn_to_refdes[comp_value].append(refdes)
        
        return mpn_to_refdes, all_refdes_to_mpn
    
    def get_refdes_from_testplan(self, testplan_file_path):
        """Get list of REFDES from TestPlan (auto-detect NEW, OLD, or NEW2 format)"""
        xl = pd.ExcelFile(testplan_file_path)
        sheet_names_lower = [s.lower() for s in xl.sheet_names]
        
        # Check if new format (has "Testplan" sheet - case-insensitive)
        if 'testplan' in sheet_names_lower:
            # NEW format: single sheet
            testplan_sheet = xl.sheet_names[sheet_names_lower.index('testplan')]
            return self._get_refdes_from_new_format(testplan_file_path, testplan_sheet)
        # Check if NEW2 format (has IC, Connector & Switch, Crystal, LED, Others sheets)
        elif any(sheet in sheet_names_lower for sheet in ['ic', 'connector & switch', 'crystal', 'led', 'others']):
            # NEW2 format: 5 sheets
            return self._get_refdes_from_new2_format(testplan_file_path)
        else:
            # OLD format: multiple sheets
            return self._get_refdes_from_old_format(testplan_file_path)
    
    def _get_refdes_from_new_format(self, testplan_file_path, sheet_name):
        """Helper: Get REFDES from NEW format (single sheet)"""
        try:
            df = pd.read_excel(testplan_file_path, sheet_name=sheet_name)
            refdes_list = []
            
            for idx, row in df.iterrows():
                refdes = str(row.get('REFDES', '')).strip()
                if refdes and refdes != 'nan':
                    refdes_list.append(refdes)
            
            return refdes_list
        except Exception as e:
            raise Exception(f"Error reading REFDES from Testplan sheet (new format): {str(e)}")
    
    def _get_refdes_from_old_format(self, testplan_file_path):
        """Helper: Get REFDES from OLD format (multiple sheets) with multi-row header detection"""
        refdes_list = []
        
        # Get all available sheets
        xl = pd.ExcelFile(testplan_file_path)
        available_sheets = xl.sheet_names
        
        # Expected sheets for OLD format
        expected_sheets = ['IC-CLK', 'CON-SKT-HDR', 'TRS-SWT-LED']
        
        # Find which expected sheets exist
        sheets_to_process = [s for s in expected_sheets if s in available_sheets]
        
        # Process found sheets
        for sheet_name in sheets_to_process:
            try:
                # Check if sheet has multi-row header (merged cells)
                df_test = pd.read_excel(testplan_file_path, sheet_name=sheet_name, header=None)
                has_multirow_header = False
                if len(df_test) > 2:
                    # Check if row 0 has "REFDES" and row 1 column 0 is empty (has column names in other columns)
                    row0_first_cell = str(df_test.iloc[0, 0]).strip() if pd.notna(df_test.iloc[0, 0]) else ''
                    row1_first_cell = str(df_test.iloc[1, 0]).strip() if pd.notna(df_test.iloc[1, 0]) else ''
                    
                    # Multi-row header: row 0 has "REFDES", row 1 column 0 is empty (column names in other columns)
                    # Normal header: row 0 has "REFDES", row 1 column 0 has component REFDES
                    has_multirow_header = (row0_first_cell == 'REFDES' and 
                                         (row1_first_cell == '' or row1_first_cell == 'nan'))
                
                if has_multirow_header:
                    # Multi-row header - process from row 2
                    for idx in range(2, len(df_test)):
                        row = df_test.iloc[idx]
                        refdes = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
                        if refdes and refdes != 'nan':
                            refdes_list.append(refdes)
                else:
                    # Normal header - use standard parsing
                    # Check if row 0 is actually data (REFDES looks like a component)
                    df_check = pd.read_excel(testplan_file_path, sheet_name=sheet_name, header=None)
                    row0_refdes = str(df_check.iloc[0, 0]).strip() if pd.notna(df_check.iloc[0, 0]) else ''
                    row1_refdes = str(df_check.iloc[1, 0]).strip() if len(df_check) > 1 and pd.notna(df_check.iloc[1, 0]) else ''
                    
                    # If row 0 has REFDES that looks like a component (not "REFDES"), data starts at row 0
                    # If row 0 has "REFDES" but row 1 has component REFDES, data also starts at row 0
                    if (row0_refdes and row0_refdes != 'REFDES' and row0_refdes != 'nan') or \
                       (row0_refdes == 'REFDES' and row1_refdes and row1_refdes != 'nan' and row1_refdes != ''):
                        # Data starts at row 0, read with header=None
                        df = df_check
                        for idx in range(0, len(df)):
                            row = df.iloc[idx]
                            refdes = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
                            if refdes and refdes != 'nan' and refdes != 'REFDES':
                                refdes_list.append(refdes)
                    else:
                        # Normal header - use standard parsing
                        df = pd.read_excel(testplan_file_path, sheet_name=sheet_name)
                        for idx, row in df.iterrows():
                            refdes = str(row.get('REFDES', '')).strip()
                            if refdes and refdes != 'nan':
                                refdes_list.append(refdes)
            except Exception as e:
                pass
        
        return refdes_list
    
    def _get_refdes_from_new2_format(self, testplan_file_path):
        """Helper: Get REFDES from NEW2 format (5 sheets: IC, Connector & Switch, Crystal, LED, Others)"""
        refdes_list = []
        
        # Get all available sheets
        xl = pd.ExcelFile(testplan_file_path)
        available_sheets = xl.sheet_names
        
        # Expected sheets for NEW2 format
        expected_sheets = ['IC', 'Connector & Switch', 'Crystal', 'LED', 'Others']
        
        # Find which expected sheets exist
        sheets_to_process = [s for s in expected_sheets if s in available_sheets]
        
        # Process found sheets
        for sheet_name in sheets_to_process:
            try:
                df = pd.read_excel(testplan_file_path, sheet_name=sheet_name)
                columns = df.columns.tolist()
                
                # Check if first row is header or data
                if 'Device' in columns:
                    # Row 0 is header, data starts from row 1
                    for idx, row in df.iterrows():
                        device_str = str(row.get('Device', '')).strip()
                        if device_str and device_str != 'nan' and device_str != 'Device':
                            # Split REFDES by comma (multiple REFDES on same row)
                            refdes_list = [r.strip() for r in device_str.split(',') if r.strip()]
                            for refdes in refdes_list:
                                if refdes and refdes != 'nan':
                                    refdes_list.append(refdes)
                else:
                    # Row 0 might be data, check
                    for idx, row in df.iterrows():
                        device_str = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
                        if device_str and device_str != 'nan' and device_str != 'Device':
                            # Split REFDES by comma (multiple REFDES on same row)
                            refdes_list.extend([r.strip() for r in device_str.split(',') if r.strip()])
            except Exception as e:
                pass
        
        return refdes_list
    
    def _get_original_sheet_from_old_format(self, testplan_file_path):
        """Helper: Get original sheet names from OLD format (3 sheets: IC-CLK, CON-SKT-HDR, TRS-SWT-LED)"""
        refdes_to_sheet = {}
        
        # Get all available sheets
        xl = pd.ExcelFile(testplan_file_path)
        available_sheets = xl.sheet_names
        
        # Expected sheets for OLD format
        expected_sheets = ['IC-CLK', 'CON-SKT-HDR', 'TRS-SWT-LED']
        
        # Find which expected sheets exist
        sheets_to_process = [s for s in expected_sheets if s in available_sheets]
        
        # Process found sheets
        for sheet_name in sheets_to_process:
            try:
                df = pd.read_excel(testplan_file_path, sheet_name=sheet_name)
                columns = df.columns.tolist()
                
                # Check if first row is header or data
                if 'REFDES' in columns:
                    # Row 0 is header, data starts from row 1
                    for idx, row in df.iterrows():
                        refdes = str(row.get('REFDES', '')).strip()
                        if refdes and refdes != 'nan' and refdes != 'REFDES':
                            refdes_to_sheet[refdes] = sheet_name
                else:
                    # Row 0 might be data, check
                    for idx, row in df.iterrows():
                        refdes = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
                        if refdes and refdes != 'nan' and refdes != 'REFDES':
                            refdes_to_sheet[refdes] = sheet_name
            except Exception as e:
                pass
        
        return refdes_to_sheet
    
    def parse_testplan_excel_new_format(self, testplan_file_path, sheet_name='Testplan'):
        """Parse TestPlan.xlsx file with NEW format (single 'Testplan' sheet) - no filtering"""
        try:
            df = pd.read_excel(testplan_file_path, sheet_name=sheet_name)
            columns = df.columns.tolist()
            
            refdes_to_test_info = {}
            refdes_to_sheet = {}  # Track all REFDES with their sheet
            filtered_refdes = []  # Will be empty since we don't filter during parsing
            
            for idx, row in df.iterrows():
                refdes = str(row.get('REFDES', '')).strip()
                comp_type = str(row.get('TYPE', '')).strip()
                
                # Skip if REFDES is empty
                if not refdes or refdes == 'nan':
                    continue
                
                # Track sheet for all REFDES
                refdes_to_sheet[refdes] = sheet_name
                
                # Get test info
                mpn = str(row.get(' MPN ', '')).strip()
                total_pins = row.get('Total Pins', 0)
                accessible_pins = row.get('Accessible Pins', 0)
                
                # Convert to int to avoid float display
                if pd.notna(total_pins) and total_pins != '':
                    total_pins = int(float(total_pins))
                if pd.notna(accessible_pins) and accessible_pins != '':
                    accessible_pins = int(float(accessible_pins))
                
                # Get test steps from Test A, Test B, Test C, Test D, Test E
                test_steps = []
                for test_col in ['Test A', 'Test B', 'Test C', 'Test D', 'Test E']:
                    test_val = row.get(test_col, '')
                    if pd.notna(test_val) and str(test_val).strip():
                        test_steps.append(str(test_val).strip())
                
                test_info = {
                    'Total_Pin': total_pins if pd.notna(total_pins) else 0,
                    'Mandatory_Accessible_Pin': '',  # Always empty
                    'MPN': mpn,
                    'Test_Steps': test_steps,
                    'Remarks': str(row.get('Remarks', '')).strip() if pd.notna(row.get('Remarks')) else '',
                    'sheet': sheet_name
                }
                
                refdes_to_test_info[refdes] = test_info
            
            return refdes_to_test_info, filtered_refdes, refdes_to_sheet
            
        except Exception as e:
            raise Exception(f"Error reading Testplan sheet (new format): {str(e)}")
    
    def parse_testplan_excel_new2_format(self, testplan_file_path):
        """Parse TestPlan.xlsx file with NEW2 format (5 sheets: IC, Connector & Switch, Crystal, LED, Others)"""
        refdes_to_test_info = {}
        refdes_to_sheet = {}
        filtered_refdes = []
        sheets_processed = []
        
        # Get all available sheets
        xl = pd.ExcelFile(testplan_file_path)
        available_sheets = xl.sheet_names
        
        # Expected sheets for NEW2 format
        expected_sheets = ['IC', 'Connector & Switch', 'Crystal', 'LED', 'Others']
        
        # Find which expected sheets exist
        sheets_to_process = [s for s in expected_sheets if s in available_sheets]
        
        # Process found sheets
        for sheet_name in sheets_to_process:
            try:
                df = pd.read_excel(testplan_file_path, sheet_name=sheet_name)
                columns = df.columns.tolist()
                sheets_processed.append(sheet_name)
                
                # Check if first row is header or data
                if 'Device' in columns:
                    # Row 0 is header, data starts from row 1
                    for idx, row in df.iterrows():
                        device_str = str(row.get('Device', '')).strip()
                        if device_str and device_str != 'nan' and device_str != 'Device':
                            # Split REFDES by comma (multiple REFDES on same row)
                            refdes_list = [r.strip() for r in device_str.split(',') if r.strip()]
                            
                            # Get Total Pins and Accessible Pins (common for all REFDES in this row)
                            total_pins = row.get('Total Pins', 0) if 'Total Pins' in columns else 0
                            accessible_pins = row.get('Accessible Pins', 0) if 'Accessible Pins' in columns else 0
                            
                            # Convert to int
                            if pd.notna(total_pins) and total_pins != '':
                                total_pins = int(float(total_pins))
                            if pd.notna(accessible_pins) and accessible_pins != '':
                                accessible_pins = int(float(accessible_pins))
                            
                            # Collect test steps based on sheet
                            test_steps = []
                            
                            if sheet_name == 'IC':
                                # IC sheet: TestJet, Clamping Diode, Boundary Scan, Flash Programming, Test Library, Voltage, Frequency, Strain Gauge
                                test_fields = ['TestJet', 'Clamping Diode', 'Boundary Scan', 'Flash Programming', 'Test Library', 'Voltage', 'Frequency', 'Strain Gauge']
                                for field in test_fields:
                                    if field in columns:
                                        val = row.get(field, '')
                                        if pd.notna(val) and str(val).strip() == 'V':
                                            test_steps.append(field)
                            
                            elif sheet_name == 'Connector & Switch':
                                # Connector & Switch sheet: TestJet, Top Probe, Switch Probe, Mechinal Switch Activation, Cable Test, Strain Gauge
                                test_fields = ['TestJet', 'Top Probe', 'Switch Probe', 'Mechinal Switch Activation', 'Cable Test', 'Strain Gauge']
                                for field in test_fields:
                                    if field in columns:
                                        val = row.get(field, '')
                                        if pd.notna(val) and str(val).strip() == 'V':
                                            test_steps.append(field)
                            
                            elif sheet_name == 'Crystal':
                                # Crystal sheet: Frequency
                                if 'Frequency' in columns:
                                    val = row.get('Frequency', '')
                                    if pd.notna(val) and str(val).strip() == 'V':
                                        test_steps.append('Frequency')
                            
                            elif sheet_name == 'LED':
                                # LED sheet: Diode Test, Color Test, Intensity Test
                                test_fields = ['Diode Test', 'Color Test', 'Intensity Test']
                                for field in test_fields:
                                    if field in columns:
                                        val = row.get(field, '')
                                        if pd.notna(val) and str(val).strip() == 'V':
                                            test_steps.append(field)
                            
                            elif sheet_name == 'Others':
                                # Others sheet: no test types
                                pass
                            
                            # Get remarks
                            remarks = row.get('Comment', '') if 'Comment' in columns else ''
                            
                            # Process each REFDES
                            for refdes in refdes_list:
                                refdes_to_sheet[refdes] = sheet_name
                                
                                test_info = {
                                    'Total_Pin': total_pins if pd.notna(total_pins) else 0,
                                    'Mandatory_Accessible_Pin': '',  # Always empty
                                    'Test_Steps': test_steps,
                                    'Remarks': str(remarks).strip() if pd.notna(remarks) else '',
                                    'sheet': sheet_name
                                }
                                
                                refdes_to_test_info[refdes] = test_info
                else:
                    # Row 0 might be data, check
                    for idx, row in df.iterrows():
                        device_str = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
                        if device_str and device_str != 'nan' and device_str != 'Device':
                            # Split REFDES by comma (multiple REFDES on same row)
                            refdes_list = [r.strip() for r in device_str.split(',') if r.strip()]
                            
                            # Get Total Pins and Accessible Pins (common for all REFDES in this row)
                            total_pins = row.iloc[2] if len(row) > 2 else 0
                            accessible_pins = row.iloc[3] if len(row) > 3 else 0
                            
                            # Convert to int
                            if pd.notna(total_pins) and total_pins != '':
                                total_pins = int(float(total_pins))
                            if pd.notna(accessible_pins) and accessible_pins != '':
                                accessible_pins = int(float(accessible_pins))
                            
                            # Collect test steps based on sheet
                            test_steps = []
                            
                            if sheet_name == 'IC':
                                # IC sheet: TestJet, Clamping Diode, Boundary Scan, Flash Programming, Test Library, Voltage, Frequency, Strain Gauge
                                test_fields = ['TestJet', 'Clamping Diode', 'Boundary Scan', 'Flash Programming', 'Test Library', 'Voltage', 'Frequency', 'Strain Gauge']
                                for i, field in enumerate(test_fields):
                                    if i + 4 < len(row):
                                        val = row.iloc[i + 4]
                                        if pd.notna(val) and str(val).strip() == 'V':
                                            test_steps.append(field)
                            
                            elif sheet_name == 'Connector & Switch':
                                # Connector & Switch sheet: TestJet, Top Probe, Switch Probe, Mechinal Switch Activation, Cable Test, Strain Gauge
                                test_fields = ['TestJet', 'Top Probe', 'Switch Probe', 'Mechinal Switch Activation', 'Cable Test', 'Strain Gauge']
                                for i, field in enumerate(test_fields):
                                    if i + 4 < len(row):
                                        val = row.iloc[i + 4]
                                        if pd.notna(val) and str(val).strip() == 'V':
                                            test_steps.append(field)
                            
                            elif sheet_name == 'Crystal':
                                # Crystal sheet: Frequency
                                if len(row) > 4:
                                    val = row.iloc[4]
                                    if pd.notna(val) and str(val).strip() == 'V':
                                        test_steps.append('Frequency')
                            
                            elif sheet_name == 'LED':
                                # LED sheet: Diode Test, Color Test, Intensity Test
                                test_fields = ['Diode Test', 'Color Test', 'Intensity Test']
                                for i, field in enumerate(test_fields):
                                    if i + 2 < len(row):
                                        val = row.iloc[i + 2]
                                        if pd.notna(val) and str(val).strip() == 'V':
                                            test_steps.append(field)
                            
                            elif sheet_name == 'Others':
                                # Others sheet: no test types
                                pass
                            
                            # Get remarks
                            remarks = row.iloc[-1] if len(row) > 0 else ''
                            
                            # Process each REFDES
                            for refdes in refdes_list:
                                refdes_to_sheet[refdes] = sheet_name
                                
                                test_info = {
                                    'Total_Pin': total_pins if pd.notna(total_pins) else 0,
                                    'Mandatory_Accessible_Pin': '',  # Always empty
                                    'Test_Steps': test_steps,
                                    'Remarks': str(remarks).strip() if pd.notna(remarks) else '',
                                    'sheet': sheet_name
                                }
                                
                                refdes_to_test_info[refdes] = test_info
            except Exception as e:
                pass
        
        return refdes_to_test_info, filtered_refdes, refdes_to_sheet, sheets_processed

    def create_testplan_combine_sheet_new2_format(self, testplan_file_path, bom_file_path):
        """Create Testplan_Combine sheet from IC, Connector & Switch, Crystal, LED, Others sheets (NEW2 format)"""
        try:
            # Read BOM to get MPN for each REFDES
            with open(bom_file_path, 'r', encoding='utf-8') as f:
                html_content = f.read()

            from bs4 import BeautifulSoup
            soup = BeautifulSoup(html_content, 'html.parser')
            table = soup.find('table')

            if not table:
                return False

            headers = []
            header_row = table.find('tr')
            if header_row:
                for th in header_row.find_all('td'):
                    headers.append(th.get_text().strip())

            refdes_to_mpn = {}
            if 'REFDES' in headers and 'COMP_VALUE' in headers:
                refdes_idx = headers.index('REFDES')
                comp_value_idx = headers.index('COMP_VALUE')

                rows = table.find_all('tr')[1:]
                for row in rows:
                    cells = row.find_all('td')
                    if len(cells) > max(refdes_idx, comp_value_idx):
                        refdes = cells[refdes_idx].get_text().strip()
                        mpn = cells[comp_value_idx].get_text().strip()
                        if refdes and mpn:
                            refdes_to_mpn[refdes] = mpn

            # Read all 5 sheets
            xl = pd.ExcelFile(testplan_file_path)
            combined_data = []

            for sheet_name in ['IC', 'Connector & Switch', 'Crystal', 'LED', 'Others']:
                if sheet_name not in xl.sheet_names:
                    continue

                df = pd.read_excel(testplan_file_path, sheet_name=sheet_name)
                columns = df.columns.tolist()

                # Check if first row is header or data
                if 'Device' in columns:
                    # Row 0 is header, data starts from row 1
                    for idx, row in df.iterrows():
                        device_str = str(row.get('Device', '')).strip()
                        if device_str and device_str != 'nan' and device_str != 'Device':
                            # Split REFDES by comma (multiple REFDES on same row)
                            refdes_list = [r.strip() for r in device_str.split(',') if r.strip()]
                            
                            # Get Total Pins and Accessible Pins (common for all REFDES in this row)
                            total_pins = row.get('Total Pins', 0) if 'Total Pins' in columns else 0
                            accessible_pins = row.get('Accessible Pins', 0) if 'Accessible Pins' in columns else 0
                            
                            # Convert to int
                            if pd.notna(total_pins) and total_pins != '':
                                total_pins = int(float(total_pins))
                            if pd.notna(accessible_pins) and accessible_pins != '':
                                accessible_pins = int(float(accessible_pins))
                            
                            # Collect test steps from fields - collect header if value is "V"
                            test_steps = []
                            
                            # Get all columns and check for "V"
                            for col_idx, col in enumerate(columns):
                                if col in ['Device', 'Description', 'Total Pins', 'Accessible Pins', 'Coverage Status', 'Comment']:
                                    continue
                                
                                val = row.get(col, '')
                                if pd.notna(val) and str(val).strip() == 'V':
                                    test_steps.append(col)
                            
                            # Get remarks
                            remarks = row.get('Comment', '') if 'Comment' in columns else ''
                            
                            # Process each REFDES
                            for refdes in refdes_list:
                                # Get MPN from BOM
                                mpn = refdes_to_mpn.get(refdes, '')
                                
                                # Add to combined data
                                combined_data.append({
                                    'MPN': mpn,
                                    'REFDES': refdes,
                                    'TYPE': '',
                                    'Total Pins': total_pins,
                                    'Accessible Pins': accessible_pins,
                                    'Test A': test_steps[0] if len(test_steps) > 0 else '',
                                    'Test B': test_steps[1] if len(test_steps) > 1 else '',
                                    'Test C': test_steps[2] if len(test_steps) > 2 else '',
                                    'Test D': test_steps[3] if len(test_steps) > 3 else '',
                                    'Test E': test_steps[4] if len(test_steps) > 4 else '',
                                    'Remarks': remarks
                                })
                else:
                    # Row 0 might be data, check
                    for idx, row in df.iterrows():
                        device_str = str(row.iloc[0]).strip() if pd.notna(row.iloc[0]) else ''
                        if device_str and device_str != 'nan' and device_str != 'Device':
                            # Split REFDES by comma (multiple REFDES on same row)
                            refdes_list = [r.strip() for r in device_str.split(',') if r.strip()]
                            
                            # Get Total Pins and Accessible Pins (common for all REFDES in this row)
                            total_pins = row.iloc[2] if len(row) > 2 else 0
                            accessible_pins = row.iloc[3] if len(row) > 3 else 0
                            
                            # Convert to int
                            if pd.notna(total_pins) and total_pins != '':
                                total_pins = int(float(total_pins))
                            if pd.notna(accessible_pins) and accessible_pins != '':
                                accessible_pins = int(float(accessible_pins))
                            
                            # Collect test steps from fields - collect header if value is "V"
                            test_steps = []
                            
                            # Get all columns and check for "V"
                            for col_idx, col in enumerate(columns):
                                if col in ['Device', 'Description', 'Total Pins', 'Accessible Pins', 'Coverage Status', 'Comment']:
                                    continue
                                
                                val = row.get(col, '')
                                if pd.notna(val) and str(val).strip() == 'V':
                                    test_steps.append(col)
                            
                            # Get remarks
                            remarks = row.iloc[-1] if len(row) > 0 else ''
                            
                            # Process each REFDES
                            for refdes in refdes_list:
                                # Get MPN from BOM
                                mpn = refdes_to_mpn.get(refdes, '')
                                
                                # Add to combined data
                                combined_data.append({
                                    'MPN': mpn,
                                    'REFDES': refdes,
                                    'TYPE': '',
                                    'Total Pins': total_pins,
                                    'Accessible Pins': accessible_pins,
                                    'Test A': test_steps[0] if len(test_steps) > 0 else '',
                                    'Test B': test_steps[1] if len(test_steps) > 1 else '',
                                    'Test C': test_steps[2] if len(test_steps) > 2 else '',
                                    'Test D': test_steps[3] if len(test_steps) > 3 else '',
                                    'Test E': test_steps[4] if len(test_steps) > 4 else '',
                                    'Remarks': remarks
                                })

            # Create DataFrame
            df_combined = pd.DataFrame(combined_data)

            # Write to Testplan_Combine sheet
            with pd.ExcelWriter(testplan_file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                df_combined.to_excel(writer, sheet_name='Testplan_Combine', index=False)

            return True
        except Exception as e:
            print(f"Error creating Testplan_Combine sheet (NEW2 format): {str(e)}")
            return False

    def create_testplan_combine_sheet(self, testplan_file_path, bom_file_path):
        """Create Testplan_Combine sheet from IC-CLK, CON-SKT-HDR, TRS-SWT-LED sheets"""
        try:
            # Read BOM to get MPN for each REFDES
            with open(bom_file_path, 'r', encoding='utf-8') as f:
                html_content = f.read()
            
            from bs4 import BeautifulSoup
            soup = BeautifulSoup(html_content, 'html.parser')
            table = soup.find('table')
            
            if not table:
                return False
            
            headers = []
            header_row = table.find('tr')
            if header_row:
                for th in header_row.find_all('td'):
                    headers.append(th.get_text().strip())
            
            refdes_to_mpn = {}
            if 'REFDES' in headers and 'COMP_VALUE' in headers:
                refdes_idx = headers.index('REFDES')
                comp_value_idx = headers.index('COMP_VALUE')
                
                rows = table.find_all('tr')[1:]
                for row in rows:
                    cells = row.find_all('td')
                    if len(cells) > max(refdes_idx, comp_value_idx):
                        refdes = cells[refdes_idx].get_text().strip()
                        mpn = cells[comp_value_idx].get_text().strip()
                        if refdes and mpn:
                            refdes_to_mpn[refdes] = mpn
            
            # Read all 3 sheets
            xl = pd.ExcelFile(testplan_file_path)
            combined_data = []
            
            for sheet_name in ['IC-CLK', 'CON-SKT-HDR', 'TRS-SWT-LED']:
                if sheet_name not in xl.sheet_names:
                    continue
                
                df = pd.read_excel(testplan_file_path, sheet_name=sheet_name)
                columns = df.columns.tolist()
                
                # Check if first row is header or data
                if pd.isna(df.iloc[0]['REFDES']) or str(df.iloc[0]['REFDES']).strip() == '':
                    df = df.iloc[1:].reset_index(drop=True)
                
                for idx, row in df.iterrows():
                    refdes = str(row.get('REFDES', '')).strip()
                    if refdes and refdes != 'nan':
                        # Get MPN from BOM
                        mpn = refdes_to_mpn.get(refdes, '')
                        
                        # Get Total Pins and Accessible Pins
                        total_pins = row.get('Total Pins', 0) if 'Total Pins' in columns else 0
                        accessible_pins = row.get('Accessible Pins', 0) if 'Accessible Pins' in columns else 0
                        
                        # Convert to int
                        if pd.notna(total_pins) and total_pins != '':
                            total_pins = int(float(total_pins))
                        if pd.notna(accessible_pins) and accessible_pins != '':
                            accessible_pins = int(float(accessible_pins))
                        
                        # Collect test steps from fields - collect header if value is "V"
                        test_steps = []
                        
                        # Get all columns and check for "V"
                        for col_idx, col in enumerate(columns):
                            if col in ['REFDES', 'Total Pins', 'Accessible Pins', 'Remarks', 'Coverage Status']:
                                continue
                            
                            val = row.get(col, '')
                            if pd.notna(val) and str(val).strip() == 'V':
                                # IC-CLK specific rules
                                if sheet_name == 'IC-CLK':
                                    # I-M columns (index 8-12) -> FRU, MAC, MCU, CPLD, VR (always)
                                    if 8 <= col_idx <= 12:
                                        test_step_map = ['FRU', 'MAC', 'MCU', 'CPLD', 'VR']
                                        if col_idx - 8 < len(test_step_map):
                                            test_steps.append(test_step_map[col_idx - 8])
                                    # N-O columns (index 13-14) -> FreqCheck (always)
                                    elif 13 <= col_idx <= 14:
                                        test_steps.append('FreqCheck')
                                    else:
                                        # Other columns, use header
                                        test_steps.append(col)
                                else:
                                    # Other sheets, use header
                                    test_steps.append(col)
                        
                        # Get remarks
                        remarks = row.get('Remarks', '') if 'Remarks' in columns else ''
                        
                        # Create row in new format
                        combined_row = {
                            'MPN': mpn,
                            'REFDES': refdes,
                            'TYPE': '',
                            'Total Pins': total_pins,
                            'Accessible Pins': accessible_pins,
                            'Test A': test_steps[0] if len(test_steps) > 0 else '',
                            'Test B': test_steps[1] if len(test_steps) > 1 else '',
                            'Test C': test_steps[2] if len(test_steps) > 2 else '',
                            'Test D': test_steps[3] if len(test_steps) > 3 else '',
                            'Test E': test_steps[4] if len(test_steps) > 4 else '',
                            'Remarks': remarks
                        }
                        combined_data.append(combined_row)
            
            # Create DataFrame
            df_combined = pd.DataFrame(combined_data)
            
            # Write to Testplan_Combine sheet
            with pd.ExcelWriter(testplan_file_path, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                df_combined.to_excel(writer, sheet_name='Testplan_Combine', index=False)
            
            return True
        except Exception as e:
            print(f"Error creating Testplan_Combine sheet: {str(e)}")
            return False
    
    def parse_testplan_excel(self, testplan_file_path, sheets_processed):
        """Parse TestPlan.xlsx file with OLD format (multiple sheets) - no filtering"""
        refdes_to_test_info = {}
        refdes_to_sheet = {}  # Track all REFDES with their sheet
        filtered_refdes = []  # Will be empty since we don't filter during parsing
        
        # Get all available sheets
        xl = pd.ExcelFile(testplan_file_path)
        available_sheets = xl.sheet_names
        
        # Expected sheets for OLD format
        expected_sheets = ['IC-CLK', 'CON-SKT-HDR', 'TRS-SWT-LED']
        
        # Find which expected sheets exist
        sheets_to_process = [s for s in expected_sheets if s in available_sheets]
        
        # Process found sheets using simple logic from old file
        for sheet_name in sheets_to_process:
            try:
                if sheet_name == 'IC-CLK':
                    # Read IC-CLK sheet
                    df = pd.read_excel(testplan_file_path, sheet_name=sheet_name)
                    columns = df.columns.tolist()
                    sheets_processed.append(sheet_name)
                    
                    # Check if first row is header or data
                    if pd.isna(df.iloc[0]['REFDES']) or str(df.iloc[0]['REFDES']).strip() == '':
                        df = df.iloc[1:].reset_index(drop=True)
                    
                    for idx, row in df.iterrows():
                        refdes = str(row.get('REFDES', '')).strip()
                        if refdes and refdes != 'nan':
                            # Track sheet for all REFDES
                            refdes_to_sheet[refdes] = sheet_name
                            
                            total_pins = row.get('Total Pins', 0)
                            accessible_pins = row.get('Accessible Pins', 0)
                            
                            # Convert to int to avoid float display
                            if pd.notna(total_pins) and total_pins != '':
                                total_pins = int(float(total_pins))
                            if pd.notna(accessible_pins) and accessible_pins != '':
                                accessible_pins = int(float(accessible_pins))
                            
                            test_info = {
                                'Total_Pin': total_pins if pd.notna(total_pins) else 0,
                                'Mandatory_Accessible_Pin': '',  # Always empty
                                'Test_Steps': [],
                                'Testjet': str(row.get('Testjet', '')).strip() if 'Testjet' in columns else '',
                                'Library Test': str(row.get('Library Test', '')).strip() if 'Library Test' in columns else '',
                                'Boundary Scan': str(row.get('Boundary Scan', '')).strip() if 'Boundary Scan' in columns else '',
                                'Power Check': str(row.get('Power Check', '')).strip() if 'Power Check' in columns else '',
                                'On Baord Programming': str(row.get('On Baord Programming', '')).strip() if 'On Baord Programming' in columns else '',
                                'FRU': str(row.iloc[8]) if len(row) > 8 and pd.notna(row.iloc[8]) else '',
                                'MAC': str(row.iloc[9]) if len(row) > 9 and pd.notna(row.iloc[9]) else '',
                                'MCU': str(row.iloc[10]) if len(row) > 10 and pd.notna(row.iloc[10]) else '',
                                'CPLD': str(row.iloc[11]) if len(row) > 11 and pd.notna(row.iloc[11]) else '',
                                'VR': str(row.get('VR', '')).strip() if 'VR' in columns else '',
                                'Frequency Measurement': str(row.get('Frequency Measurement', '')).strip() if 'Frequency Measurement' in columns else '',
                                'Strain Gauge': str(row.get('Strain Gauge', '')).strip() if 'Strain Gauge' in columns else '',
                                'Coverage Status': str(row.get('Coverage Status', '')).strip() if 'Coverage Status' in columns else '',
                                'Remarks': str(row.get('Remarks', '')).strip() if 'Remarks' in columns else '',
                                'sheet': sheet_name
                            }
                            
                            refdes_to_test_info[refdes] = test_info
                elif sheet_name == 'CON-SKT-HDR':
                    # Read CON-SKT-HDR sheet
                    df = pd.read_excel(testplan_file_path, sheet_name=sheet_name)
                    columns = df.columns.tolist()
                    sheets_processed.append(sheet_name)
                    
                    for idx, row in df.iterrows():
                        refdes = str(row.get('REFDES', '')).strip()
                        if refdes and refdes != 'nan':
                            # Track sheet for all REFDES
                            refdes_to_sheet[refdes] = sheet_name
                            
                            total_pins = row.get('Total Pins', 0) if 'Total Pins' in columns else 0
                            accessible_pins = row.get('Accessible Pins', 0) if 'Accessible Pins' in columns else 0
                            
                            # Convert to int to avoid float display
                            if pd.notna(total_pins) and total_pins != '':
                                total_pins = int(float(total_pins))
                            if pd.notna(accessible_pins) and accessible_pins != '':
                                accessible_pins = int(float(accessible_pins))
                            
                            test_info = {
                                'Total_Pin': total_pins if pd.notna(total_pins) else 0,
                                'Mandatory_Accessible_Pin': '',  # Always empty
                                'Test_Steps': [],
                                'Testjet': str(row.get('Testjet', '')).strip() if 'Testjet' in columns else '',
                                'Library Test': str(row.get('Library Test', '')).strip() if 'Library Test' in columns else '',
                                'Boundary Scan': str(row.get('Boundary Scan', '')).strip() if 'Boundary Scan' in columns else '',
                                'Power Check': str(row.get('Power Check', '')).strip() if 'Power Check' in columns else '',
                                'Pin Probing': str(row.get('Pin Probing', '')).strip() if 'Pin Probing' in columns else '',
                                'Switch Probe': str(row.get('Switch Probe', '')).strip() if 'Switch Probe' in columns else '',
                                'Mating Card Test': str(row.get('Mating Card Test', '')).strip() if 'Mating Card Test' in columns else '',
                                'On Baord Programming': '',
                                'FRU': '',
                                'MAC': '',
                                'MCU': '',
                                'CPLD': '',
                                'VR': '',
                                'Frequency Measurement': '',
                                'Strain Gauge': str(row.get('Strain Gauge', '')).strip() if 'Strain Gauge' in columns else '',
                                'Coverage Status': str(row.get('Coverage Status', '')).strip() if 'Coverage Status' in columns else '',
                                'Remarks': str(row.get('Remarks', '')).strip() if 'Remarks' in columns else '',
                                'sheet': sheet_name
                            }
                            
                            refdes_to_test_info[refdes] = test_info
                elif sheet_name == 'TRS-SWT-LED':
                    # Read TRS-SWT-LED sheet
                    df = pd.read_excel(testplan_file_path, sheet_name=sheet_name)
                    columns = df.columns.tolist()
                    sheets_processed.append(sheet_name)
                    
                    # Check if first row is header or data
                    if pd.isna(df.iloc[0]['REFDES']) or str(df.iloc[0]['REFDES']).strip() == '':
                        df = df.iloc[1:].reset_index(drop=True)
                    
                    for idx, row in df.iterrows():
                        refdes = str(row.get('REFDES', '')).strip()
                        if refdes and refdes != 'nan':
                            # Track sheet for all REFDES
                            refdes_to_sheet[refdes] = sheet_name
                            
                            total_pins = row.get('Total Pins', 0) if 'Total Pins' in columns else 0
                            accessible_pins = row.get('Accessible Pins', 0) if 'Accessible Pins' in columns else 0
                            
                            # Convert to int to avoid float display
                            if pd.notna(total_pins) and total_pins != '':
                                total_pins = int(float(total_pins))
                            if pd.notna(accessible_pins) and accessible_pins != '':
                                accessible_pins = int(float(accessible_pins))
                            
                            test_info = {
                                'Total_Pin': total_pins if pd.notna(total_pins) else 0,
                                'Mandatory_Accessible_Pin': '',  # Always empty
                                'Test_Steps': [],
                                'Testjet': str(row.get('Testjet', '')).strip() if 'Testjet' in columns else '',
                                'Library Test': str(row.get('Library Test', '')).strip() if 'Library Test' in columns else '',
                                'Boundary Scan': '',
                                'Power Check': str(row.get('Power Check', '')).strip() if 'Power Check' in columns else '',
                                'On Baord Programming': '',
                                'FRU': '',
                                'MAC': '',
                                'MCU': '',
                                'CPLD': '',
                                'VR': '',
                                'Frequency Measurement': '',
                                'Strain Gauge': '',
                                'Coverage Status': str(row.get('Coverage Status', '')).strip() if 'Coverage Status' in columns else '',
                                'Remarks': str(row.get('Remarks', '')).strip() if 'Remarks' in columns else '',
                                'On_Off_Test': str(row.get('On/Off Test', '')).strip() if 'On/Off Test' in columns else '',
                                'Diode_Test': str(row.get('Diode Test', '')).strip() if 'Diode Test' in columns else '',
                                'Color_Intensity_Test': str(row.get('Color/Intensity Test', '')).strip() if 'Color/Intensity Test' in columns else '',
                                'sheet': sheet_name
                            }
                            
                            refdes_to_test_info[refdes] = test_info
            except Exception as e:
                pass
        
        return refdes_to_test_info, refdes_to_sheet, filtered_refdes
    
    def create_row_from_test_infos(self, mpn, test_infos, project_name=''):
        """Create CSV row from multiple test info dicts"""
        # Collect all test steps
        test_steps = []
        seen_tests = set()
        total_pin = 0
        accessible_pin = 0
        remarks = []
        
        for test_info in test_infos:
            # Convert to int for comparison
            try:
                total_pin_val = int(test_info.get('Total_Pin', 0)) if test_info.get('Total_Pin') else 0
                accessible_pin_val = int(test_info.get('Mandatory_Accessible_Pin', 0)) if test_info.get('Mandatory_Accessible_Pin') else 0
            except:
                total_pin_val = 0
                accessible_pin_val = 0
            
            total_pin = max(total_pin, total_pin_val)
            accessible_pin = max(accessible_pin, accessible_pin_val)
            
            # Check if NEW format (has Test_Steps with data)
            if 'Test_Steps' in test_info and test_info['Test_Steps']:
                for test_step in test_info['Test_Steps']:
                    # Skip NaN from pandas (not string "Nan")
                    if pd.isna(test_step) or (isinstance(test_step, float) and (test_step != test_step)):  # NaN check
                        continue
                    test_step_str = str(test_step).strip()
                    # Skip NaN, nan, empty values
                    if not test_step_str or test_step_str.lower() == 'nan':
                        continue
                    if test_step_str not in seen_tests:
                        # Remove :V suffix
                        test_step_str = test_step_str.replace(':V', '').strip()
                        test_steps.append(test_step_str)
                        seen_tests.add(test_step_str)
            else:
                # OLD format - collect from various fields
                for field in ['Testjet', 'Library Test', 'Boundary Scan', 'Power Check', 
                             'FRU', 'MAC', 'MCU', 'CPLD', 'VR',
                             'Frequency Measurement', 'Strain Gauge', 'Pin Probing', 'Switch Probe',
                             'Mating Card Test', 'On_Off_Test', 'Diode_Test', 'Color_Intensity_Test']:
                    val = test_info.get(field, '')
                    # Skip NaN from pandas (not string "Nan")
                    if pd.isna(val) or (isinstance(val, float) and (val != val)):  # NaN check
                        continue
                    val_str = str(val).strip()
                    # Skip NaN, nan, empty values
                    if not val_str or val_str.lower() == 'nan':
                        continue
                    # Only add if value is "V"
                    if val_str == 'V':
                        if field not in seen_tests:
                            test_steps.append(field)
                            seen_tests.add(field)
            
            remark = str(test_info.get('Remarks', '')).strip()
            if remark and remark != 'nan' and remark not in remarks:
                remarks.append(remark)
        
        # Map to Test_A, Test_B, Test_C, Test_D, Test_E
        test_a = test_steps[0] if len(test_steps) > 0 else ''
        test_b = test_steps[1] if len(test_steps) > 1 else ''
        test_c = test_steps[2] if len(test_steps) > 2 else ''
        test_d = test_steps[3] if len(test_steps) > 3 else ''
        test_e = test_steps[4] if len(test_steps) > 4 else ''
        
        return {
            'MPN': mpn,
            'Total_Pin': total_pin,
            'Mandatory_Accessible_Pin': '',  # Always empty
            'Reverse_1': '',
            'Reverse_2': '',
            'Test_A': test_a,
            'Test_B': test_b,
            'Test_C': test_c,
            'Test_D': test_d,
            'Test_E': test_e,
            'Remark': ', '.join(remarks),
            'Project': project_name
        }
    
    def create_ict_library_rows(self, mpn_to_refdes, refdes_to_test_info, project_name=''):
        """Create rows from parsed data (returns list of dicts)"""
        rows = []
        
        for mpn, refdes_list in mpn_to_refdes.items():
            # Collect test info from ALL matched REFDES
            all_test_infos = []
            
            for refdes in refdes_list:
                if refdes in refdes_to_test_info:
                    all_test_infos.append(refdes_to_test_info[refdes])
            
            if all_test_infos:
                # Check if new format (has 'Test_Steps' key)
                if 'Test_Steps' in all_test_infos[0]:
                    # NEW FORMAT: Test steps already in Test A-E columns
                    test_steps = []
                    seen_tests = set()
                    
                    for test_info in all_test_infos:
                        for test_step in test_info['Test_Steps']:
                            # Normalize to Title Case
                            test_step_normalized = test_step.title()
                            if test_step_normalized and test_step_normalized not in seen_tests:
                                test_steps.append(test_step_normalized)
                                seen_tests.add(test_step_normalized)
                    
                    # Use the first test_info for Total_Pin and other fields
                    test_info = all_test_infos[0]
                    
                    # Use MPN from Testplan if available, otherwise from BOM
                    final_mpn = test_info['MPN'] if test_info['MPN'] and test_info['MPN'] != 'nan' else mpn
                    
                    test_a = test_steps[0] if len(test_steps) > 0 else ''
                    test_b = test_steps[1] if len(test_steps) > 1 else ''
                    test_c = test_steps[2] if len(test_steps) > 2 else ''
                    test_d = test_steps[3] if len(test_steps) > 3 else ''
                    test_e = test_steps[4] if len(test_steps) > 4 else ''
                    
                    row = {
                        'MPN': final_mpn,
                        'Total_Pin': str(int(float(test_info['Total_Pin']))) if pd.notna(test_info['Total_Pin']) and test_info['Total_Pin'] != '' else '',
                        'Mandatory_Accessible_Pin': str(int(float(test_info['Mandatory_Accessible_Pin']))) if pd.notna(test_info['Mandatory_Accessible_Pin']) and test_info['Mandatory_Accessible_Pin'] != '' else '',
                        'Reverse_1': '',
                        'Reverse_2': '',
                        'Test_A': test_a,
                        'Test_B': test_b,
                        'Test_C': test_c,
                        'Test_D': test_d,
                        'Test_E': test_e,
                        'Remark': test_info['Remarks'] if test_info['Remarks'] and test_info['Remarks'] != 'nan' else '',
                        'Project': project_name
                    }
                    rows.append(row)
                else:
                    # OLD FORMAT: Merge test steps from sheet-specific test types
                    test_steps = []
                    seen_tests = set()
                    
                    for test_info in all_test_infos:
                        if test_info['Testjet'] and test_info['Testjet'] != 'nan':
                            test_key = f"Testjet"
                            if test_key not in seen_tests:
                                test_steps.append(test_key)
                                seen_tests.add(test_key)
                        if test_info['Library Test'] and test_info['Library Test'] != 'nan':
                            test_key = f"Library Test"
                            if test_key not in seen_tests:
                                test_steps.append(test_key)
                                seen_tests.add(test_key)
                        if test_info['Boundary Scan'] and test_info['Boundary Scan'] != 'nan':
                            test_key = f"Boundary Scan"
                            if test_key not in seen_tests:
                                test_steps.append(test_key)
                                seen_tests.add(test_key)
                        if test_info['Power Check'] and test_info['Power Check'] != 'nan':
                            test_key = f"Power Check"
                            if test_key not in seen_tests:
                                test_steps.append(test_key)
                                seen_tests.add(test_key)
                        if 'Pin Probing' in test_info and test_info['Pin Probing'] and test_info['Pin Probing'] != 'nan':
                            test_key = f"Pin Probing"
                            if test_key not in seen_tests:
                                test_steps.append(test_key)
                                seen_tests.add(test_key)
                        if 'Switch Probe' in test_info and test_info['Switch Probe'] and test_info['Switch Probe'] != 'nan':
                            test_key = f"Switch Probe"
                            if test_key not in seen_tests:
                                test_steps.append(test_key)
                                seen_tests.add(test_key)
                        if 'Mating Card Test' in test_info and test_info['Mating Card Test'] and test_info['Mating Card Test'] != 'nan':
                            test_key = f"Mating Card Test"
                            if test_key not in seen_tests:
                                test_steps.append(test_key)
                                seen_tests.add(test_key)
                        
                        programming_types = []
                        if test_info['FRU'] and test_info['FRU'] != 'nan':
                            prog_key = f"Onboard Programming-FRU"
                            programming_types.append(prog_key)
                        if test_info['MAC'] and test_info['MAC'] != 'nan':
                            prog_key = f"Onboard Programming-MAC"
                            programming_types.append(prog_key)
                        if test_info['MCU'] and test_info['MCU'] != 'nan':
                            prog_key = f"Onboard Programming-MCU"
                            programming_types.append(prog_key)
                        if test_info['CPLD'] and test_info['CPLD'] != 'nan':
                            prog_key = f"Onboard Programming-CPLD"
                            programming_types.append(prog_key)
                        if test_info['VR'] and test_info['VR'] != 'nan':
                            prog_key = f"Onboard Programming-VR"
                            programming_types.append(prog_key)
                        
                        if not programming_types and test_info['On Baord Programming'] and test_info['On Baord Programming'] != 'nan':
                            prog_key = f"On Board Programming"
                            if prog_key not in seen_tests:
                                test_steps.append(prog_key)
                                seen_tests.add(prog_key)
                        else:
                            for prog_key in programming_types:
                                if prog_key not in seen_tests:
                                    test_steps.append(prog_key)
                                    seen_tests.add(prog_key)
                        
                        if test_info['Frequency Measurement'] and test_info['Frequency Measurement'] != 'nan':
                            test_key = f"Frequency Measurement"
                            if test_key not in seen_tests:
                                test_steps.append(test_key)
                                seen_tests.add(test_key)
                        if test_info['Strain Gauge'] and test_info['Strain Gauge'] != 'nan':
                            test_key = f"Strain Gauge"
                            if test_key not in seen_tests:
                                test_steps.append(test_key)
                                seen_tests.add(test_key)
                        
                        if 'On_Off_Test' in test_info and test_info['On_Off_Test'] and test_info['On_Off_Test'] != 'nan':
                            test_key = f"On/Off Test"
                            if test_key not in seen_tests:
                                test_steps.append(test_key)
                                seen_tests.add(test_key)
                        if 'Diode_Test' in test_info and test_info['Diode_Test'] and test_info['Diode_Test'] != 'nan':
                            test_key = f"Diode Test"
                            if test_key not in seen_tests:
                                test_steps.append(test_key)
                                seen_tests.add(test_key)
                        if 'Color_Intensity_Test' in test_info and test_info['Color_Intensity_Test'] and test_info['Color_Intensity_Test'] != 'nan':
                            test_key = f"Color/Intensity Test"
                            if test_key not in seen_tests:
                                test_steps.append(test_key)
                                seen_tests.add(test_key)
                    
                    # Use the first test_info for Total_Pin and other fields
                    test_info = all_test_infos[0]
                    
                    # Convert to int to avoid float display
                    total_pin = int(float(test_info['Total_Pin'])) if test_info['Total_Pin'] else 0
                    accessible_pin = int(float(test_info['Mandatory_Accessible_Pin'])) if test_info['Mandatory_Accessible_Pin'] else 0
                    
                    test_a = test_steps[0] if len(test_steps) > 0 else ''
                    test_b = test_steps[1] if len(test_steps) > 1 else ''
                    test_c = test_steps[2] if len(test_steps) > 2 else ''
                    test_d = test_steps[3] if len(test_steps) > 3 else ''
                    test_e = test_steps[4] if len(test_steps) > 4 else ''
                    
                    row = {
                        'MPN': mpn,
                        'Total_Pin': str(total_pin) if total_pin else '',
                        'Mandatory_Accessible_Pin': str(accessible_pin) if accessible_pin else '',
                        'Reverse_1': '',
                        'Reverse_2': '',
                        'Test_A': test_a,
                        'Test_B': test_b,
                        'Test_C': test_c,
                        'Test_D': test_d,
                        'Test_E': test_e,
                        'Remark': test_info['Remarks'] if test_info['Remarks'] and test_info['Remarks'] != 'nan' else '',
                        'Project': project_name
                    }
                    rows.append(row)
        
        # Sort by MPN
        rows.sort(key=lambda x: x['MPN'])
        
        return rows
    
    def log(self, message):
        """Add message to log textbox"""
        self.log_text.insert(tk.END, message + "\n")
        self.log_text.see(tk.END)
    
    def get_database_connection(self):
        """Get database connection using config"""
        try:
            server = self.config['sql']['server']
            database = self.config['sql']['database']
            
            # Check if username/password are provided
            if 'username' in self.config['sql'] and 'password' in self.config['sql']:
                username = self.config['sql']['username']
                password = self.config['sql']['password']
                
                # Use SQL Authentication
                connection_string = (
                    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
                    f"SERVER={server};"
                    f"DATABASE={database};"
                    f"UID={username};"
                    f"PWD={password};"
                    f"TrustServerCertificate=yes;Encrypt=no"
                )
            else:
                # Use Windows Authentication (Trusted Connection)
                connection_string = (
                    f"DRIVER={{ODBC Driver 18 for SQL Server}};"
                    f"SERVER={server};"
                    f"DATABASE={database};"
                    f"Trusted_Connection=yes;TrustServerCertificate=yes;Encrypt=no"
                )
            
            conn = pyodbc.connect(connection_string)
            return conn, None
        except pyodbc.InterfaceError as e:
            return None, f"ODBC Driver not installed or not found: {str(e)}\n\nPlease install ODBC Driver 18 for SQL Server:\nhttps://learn.microsoft.com/en-us/sql/connect/odbc/download-odbc-driver-for-sql-server"
        except pyodbc.OperationalError as e:
            error_msg = str(e)
            if "Login failed" in error_msg:
                return None, f"Authentication failed. Please check username/password in config.json"
            elif "Cannot open server" in error_msg:
                return None, f"Cannot connect to SQL Server '{server}'. Please check server name and network connection"
            else:
                return None, f"Database connection error: {error_msg}"
        except pyodbc.ProgrammingError as e:
            return None, f"Database '{database}' not found or access denied: {str(e)}"
        except Exception as e:
            return None, f"Database connection error: {str(e)}"
    
    def open_file_dialog(self):
        """Open file dialog to select CSV file"""
        file_path = filedialog.askopenfilename(
            title="Select CSV File",
            filetypes=[("CSV files", "*.csv"), ("All files", "*.*")]
        )
        
        if file_path:
            self.selected_file = file_path
            self.file_label.config(text=f"Selected: {os.path.basename(file_path)}", 
                                  fg='green')
            self.run_btn.pack(pady=5)
            self.log(f"File selected: {file_path}")
    
    def validate_csv_format(self, file_path):
        """Validate CSV format - only check column count, not column names"""
        try:
            with open(file_path, 'r', newline='', encoding='utf-8') as f:
                reader = csv.reader(f)
                headers = next(reader)
                
                # Check column count (should be 11 columns)
                expected_count = 11
                if len(headers) != expected_count:
                    return False, f"Column count mismatch. Expected {expected_count}, got {len(headers)}"
                
                # Validate data types
                row_count = 0
                for row in reader:
                    row_count += 1
                    if len(row) != expected_count:
                        return False, f"Row {row_count}: Column count mismatch"

                    # Validate Total_Pin is integer (column index 1)
                    try:
                        int(row[1].strip())
                    except ValueError:
                        return False, f"Row {row_count}: Total_Pin must be integer"
                
                if row_count == 0:
                    return False, "CSV file has no data rows"
                
                return True, f"CSV format valid. {row_count} data rows found. Columns: {', '.join(headers)}"
                
        except Exception as e:
            return False, f"Error reading CSV: {str(e)}"
    
    def run_insert(self):
        """Run insert operation using parameterized queries"""
        if not self.selected_file:
            messagebox.showerror("Error", "No file selected")
            return
        
        self.log("=" * 50)
        self.log("Starting INSERT operation...")
        self.log(f"File: {self.selected_file}")
        
        # Validate CSV format
        self.log("Validating CSV format...")
        is_valid, message = self.validate_csv_format(self.selected_file)
        
        if not is_valid:
            self.log(f"ERROR: {message}")
            messagebox.showerror("Validation Error", message)
            return
        
        self.log(f"SUCCESS: {message}")
        
        # Connect to database
        self.log("Connecting to database...")
        conn, error = self.get_database_connection()
        
        if error:
            self.log(f"ERROR: {error}")
            messagebox.showerror("Database Error", error)
            return
        
        self.log("Database connected successfully")
        
        try:
            # Use transaction with rollback on failure
            conn.autocommit = False
            cursor = conn.cursor()
            
            # Read CSV and check for duplicate MPNs
            self.log("Reading CSV data...")
            with open(self.selected_file, 'r', newline='', encoding='utf-8') as f:
                reader = csv.DictReader(f)
                
                # Get column names from CSV
                csv_columns = reader.fieldnames
                self.log(f"CSV columns: {', '.join(csv_columns)}")
                
                # Map CSV columns to database columns
                column_map = {}
                for col in csv_columns:
                    col_lower = col.lower()
                    if 'mpn' in col_lower:
                        column_map['MPN'] = col
                    elif 'total_pin' in col_lower or 'total pin' in col_lower:
                        column_map['Total_Pin'] = col
                    elif 'mandatory_accessible_pin' in col_lower or 'mandatory' in col_lower:
                        column_map['Mandatory_Accessible_Pin'] = col
                    elif 'reverse_1' in col_lower or 'revert_1' in col_lower:
                        column_map['Reverse_1'] = col
                    elif 'reverse_2' in col_lower or 'revert_2' in col_lower:
                        column_map['Reverse_2'] = col
                    elif 'test_a' in col_lower:
                        column_map['Test_A'] = col
                    elif 'test_b' in col_lower:
                        column_map['Test_B'] = col
                    elif 'test_c' in col_lower:
                        column_map['Test_C'] = col
                    elif 'test_d' in col_lower:
                        column_map['Test_D'] = col
                    elif 'test_e' in col_lower:
                        column_map['Test_E'] = col
                    elif 'remark' in col_lower:
                        column_map['Remark'] = col
                
                self.log(f"Column mapping: {column_map}")
                
                # Collect all rows and MPNs
                csv_mpns = []
                rows_to_insert = []
                row_num = 0
                
                for row in reader:
                    row_num += 1
                    mpn = row[column_map['MPN']].strip()
                    csv_mpns.append(mpn)
                    
                    # Convert Total_Pin to int
                    try:
                        total_pin = int(row[column_map['Total_Pin']].strip())
                    except ValueError:
                        self.log(f"Row {row_num}: Invalid Total_Pin for MPN {mpn} - skipping")
                        continue
                    
                    # Get other columns
                    mandatory_pin = row[column_map['Mandatory_Accessible_Pin']].strip()
                    reverse_1 = row[column_map['Reverse_1']].strip() if 'Reverse_1' in column_map else ''
                    reverse_2 = row[column_map['Reverse_2']].strip() if 'Reverse_2' in column_map else ''
                    test_a = row[column_map['Test_A']].strip() if 'Test_A' in column_map else ''
                    test_b = row[column_map['Test_B']].strip() if 'Test_B' in column_map else ''
                    test_c = row[column_map['Test_C']].strip() if 'Test_C' in column_map else ''
                    test_d = row[column_map['Test_D']].strip() if 'Test_D' in column_map else ''
                    test_e = row[column_map['Test_E']].strip() if 'Test_E' in column_map else ''
                    remark = row[column_map['Remark']].strip() if 'Remark' in column_map else ''
                    
                    rows_to_insert.append({
                        'MPN': mpn,
                        'Total_Pin': total_pin,
                        'Mandatory_Accessible_Pin': mandatory_pin,
                        'Reverse_1': reverse_1,
                        'Reverse_2': reverse_2,
                        'Test_A': test_a,
                        'Test_B': test_b,
                        'Test_C': test_c,
                        'Test_D': test_d,
                        'Test_E': test_e,
                        'Remark': remark
                    })
            
            # Check for duplicate MPNs in CSV
            if len(csv_mpns) != len(set(csv_mpns)):
                duplicates = [mpn for mpn in csv_mpns if csv_mpns.count(mpn) > 1]
                self.log(f"ERROR: Duplicate MPNs found in CSV: {set(duplicates)}")
                messagebox.showerror("Duplicate MPN Error", f"CSV file contains duplicate MPNs: {', '.join(set(duplicates))}")
                return
            
            # Check for existing MPNs in database
            self.log("Checking for existing MPNs in database...")
            self.log(f"CSV MPNs count: {len(csv_mpns)}")
            
            existing_mpns_in_db = {}
            if csv_mpns:
                mpn_conditions = []
                for mpn in csv_mpns:
                    mpn_conditions.append(mpn)
                
                if mpn_conditions:
                    placeholders = ','.join(['?'] * len(mpn_conditions))
                    check_query = f"""
                    SELECT MPN, Total_Pin, Mandatory_Accessible_Pin, Reverse_1, Reverse_2, Test_A, Test_B, Test_C, Test_D, Test_E, Remark
                    FROM [STORAGESAFEDB].[dbo].[PCBA_ICT_LIBRARY]
                    WHERE MPN IN ({placeholders})
                    """
                    cursor.execute(check_query, mpn_conditions)
                    for row in cursor.fetchall():
                        db_mpn = row[0].strip()
                        existing_mpns_in_db[db_mpn] = {
                            'Total_Pin': row[1],
                            'Mandatory_Accessible_Pin': row[2],
                            'Reverse_1': row[3],
                            'Reverse_2': row[4],
                            'Test_A': row[5],
                            'Test_B': row[6],
                            'Test_C': row[7],
                            'Test_D': row[8],
                            'Test_E': row[9],
                            'Remark': row[10]
                        }
            
            self.log(f"Existing MPNs in DB count: {len(existing_mpns_in_db)}")
            self.log(f"Rows to insert count: {len(rows_to_insert)}")
            
            if existing_mpns_in_db:
                self.log(f"Found {len(existing_mpns_in_db)} MPNs already exist in database")
                
                rows_to_insert_final = []
                duplicate_rows = [(row['MPN'], row) for row in rows_to_insert if row['MPN'] in existing_mpns_in_db]
                self.log(f"Duplicate rows count: {len(duplicate_rows)}")
                
                for idx, (mpn, csv_row) in enumerate(duplicate_rows):
                    remaining_count = len(duplicate_rows) - idx
                    self.log(f"Processing duplicate MPN: {mpn} (Remaining: {remaining_count})")
                    user_choice = self.show_duplicate_popup(mpn, existing_mpns_in_db[mpn], csv_row, remaining_count)
                    self.log(f"User choice for {mpn}: {user_choice}")
                    
                    if user_choice == 'keep_old':
                        self.log(f"Keeping old data for MPN {mpn}")
                        continue
                    elif user_choice == 'update_new':
                        self.log(f"Updating new data for MPN {mpn}")
                        rows_to_insert_final.append(csv_row)
                    elif user_choice == 'keep_old_all':
                        self.log(f"Keeping old data for all remaining MPNs")
                        break
                    elif user_choice == 'update_new_all':
                        self.log(f"Updating new data for all remaining MPNs")
                        for row in rows_to_insert:
                            if row['MPN'] in existing_mpns_in_db and row not in rows_to_insert_final:
                                rows_to_insert_final.append(row)
                        break
                    elif user_choice == 'cancel':
                        self.log("User cancelled the operation")
                        messagebox.showinfo("Cancelled", "Operation cancelled by user")
                        return
                
                non_duplicate_rows = [row for row in rows_to_insert if row['MPN'] not in existing_mpns_in_db]
                self.log(f"Non-duplicate rows count: {len(non_duplicate_rows)}")
                for row in non_duplicate_rows:
                    rows_to_insert_final.append(row)
                
                self.log(f"Final rows to insert count: {len(rows_to_insert_final)}")
                rows_to_insert = rows_to_insert_final
            else:
                self.log("No existing MPNs found in database")
            
            # Insert/Update using parameterized query
            if rows_to_insert:
                self.log(f"Starting transaction for {len(rows_to_insert)} rows...")
                
                insert_query = """
                INSERT INTO [STORAGESAFEDB].[dbo].[PCBA_ICT_LIBRARY] 
                (MPN, Total_Pin, Mandatory_Accessible_Pin, Reverse_1, Reverse_2, Test_A, Test_B, Test_C, Test_D, Test_E, Remark)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """
                
                update_query = """
                UPDATE [STORAGESAFEDB].[dbo].[PCBA_ICT_LIBRARY]
                SET Total_Pin = ?, Mandatory_Accessible_Pin = ?, Reverse_1 = ?, Reverse_2 = ?, 
                    Test_A = ?, Test_B = ?, Test_C = ?, Test_D = ?, Test_E = ?, Remark = ?
                WHERE MPN = ?
                """
                
                inserted_count = 0
                updated_count = 0
                skipped_count = 0
                for row_data in rows_to_insert:
                    try:
                        mpn = row_data['MPN'][:50] if len(row_data['MPN']) > 50 else row_data['MPN']
                        mandatory_pin = row_data['Mandatory_Accessible_Pin'][:255] if len(row_data['Mandatory_Accessible_Pin']) > 255 else row_data['Mandatory_Accessible_Pin']
                        reverse_1 = row_data['Reverse_1'][:50] if len(row_data['Reverse_1']) > 50 else row_data['Reverse_1']
                        reverse_2 = row_data['Reverse_2'][:50] if len(row_data['Reverse_2']) > 50 else row_data['Reverse_2']
                        test_a = row_data['Test_A'][:255] if len(row_data['Test_A']) > 255 else row_data['Test_A']
                        test_b = row_data['Test_B'][:255] if len(row_data['Test_B']) > 255 else row_data['Test_B']
                        test_c = row_data['Test_C'][:255] if len(row_data['Test_C']) > 255 else row_data['Test_C']
                        test_d = row_data['Test_D'][:255] if len(row_data['Test_D']) > 255 else row_data['Test_D']
                        test_e = row_data['Test_E'][:255] if len(row_data['Test_E']) > 255 else row_data['Test_E']
                        remark = row_data['Remark'][:255] if len(row_data['Remark']) > 255 else row_data['Remark']
                        
                        if mpn in existing_mpns_in_db:
                            cursor.execute(update_query, (
                                row_data['Total_Pin'],
                                mandatory_pin,
                                reverse_1,
                                reverse_2,
                                test_a,
                                test_b,
                                test_c,
                                test_d,
                                test_e,
                                remark,
                                mpn
                            ))
                            updated_count += 1
                            self.log(f"Row {updated_count}: Updated MPN {mpn}")
                        else:
                            cursor.execute(insert_query, (
                                mpn,
                                row_data['Total_Pin'],
                                mandatory_pin,
                                reverse_1,
                                reverse_2,
                                test_a,
                                test_b,
                                test_c,
                                test_d,
                                test_e,
                                remark
                            ))
                            inserted_count += 1
                            self.log(f"Row {inserted_count}: Inserted MPN {mpn}")
                    except Exception as e:
                        self.log(f"ERROR processing MPN {row_data['MPN']}: {str(e)}")
                        skipped_count += 1
                        continue
                
                conn.commit()
                success_msg = f"SUCCESS: {inserted_count} rows inserted"
                if updated_count > 0:
                    success_msg += f", {updated_count} rows updated"
                if skipped_count > 0:
                    success_msg += f", {skipped_count} rows skipped"
                self.log(success_msg)
                
                display_msg = f"{inserted_count} rows inserted"
                if updated_count > 0:
                    display_msg += f"\n{updated_count} rows updated"
                if skipped_count > 0:
                    display_msg += f"\n{skipped_count} rows skipped"
                messagebox.showinfo("Success", display_msg)
            else:
                self.log("ERROR: No data to insert")
                messagebox.showerror("Error", "No data to insert")
            
        except Exception as e:
            try:
                conn.rollback()
                self.log("Transaction rolled back due to error")
            except:
                pass
            
            error_msg = str(e)
            self.log(f"ERROR: Insert failed - {error_msg}")
            import traceback
            self.log(f"Traceback: {traceback.format_exc()}")
            
            if 'unique' in error_msg.lower() or 'constraint' in error_msg.lower() or 'duplicate' in error_msg.lower():
                messagebox.showerror("Duplicate MPN Error", "Một hoặc nhiều MPN đã tồn tại trong database. Vui lòng kiểm tra lại file CSV.")
            else:
                messagebox.showerror("Insert Error", f"Failed to insert data: {error_msg}")
        finally:
            conn.close()
            self.log("Database connection closed")
            self.log("=" * 50)
    
    def show_duplicate_popup(self, mpn, existing_data, new_data, remaining_count):
        """Show popup to ask user what to do with a single duplicate MPN"""
        
        fields = [
            ('Total_Pin', 'Total_Pin'),
            ('Mandatory_Accessible_Pin', 'Mandatory_Accessible_Pin'),
            ('Reverse_1', 'Reverse_1'),
            ('Reverse_2', 'Reverse_2'),
            ('Test_A', 'Test_A'),
            ('Test_B', 'Test_B'),
            ('Test_C', 'Test_C'),
            ('Test_D', 'Test_D'),
            ('Test_E', 'Test_E'),
            ('Remark', 'Remark')
        ]
        
        changed_fields = []
        for field_name, csv_field in fields:
            old_value = str(existing_data[field_name]).strip() if existing_data[field_name] is not None else ''
            new_value = str(new_data[csv_field]).strip() if new_data[csv_field] is not None else ''
            is_different = (old_value != new_value) and not (old_value == '' and new_value == '')
            if is_different:
                changed_fields.append(field_name)
        
        if not changed_fields:
            self.log(f"No fields changed for MPN {mpn}, keeping old data")
            return 'keep_old'
        
        popup = tk.Toplevel(self.root)
        popup.title(f"Duplicate MPN: {mpn}")
        popup.geometry("800x600")
        
        popup.transient(self.root)
        popup.grab_set()
        
        message = f"MPN '{mpn}' already exists in database.\n"
        message += f"Remaining duplicates to review: {remaining_count}\n\n"
        message += "Please choose an action:"
        
        message_label = tk.Label(popup, text=message, wraplength=600, justify="left", font=("Arial", 11, "bold"))
        message_label.pack(pady=10)
        
        if changed_fields:
            summary_text = "Changed fields: " + ", ".join(changed_fields)
            summary_label = tk.Label(popup, text=summary_text, wraplength=600, justify="left", 
                                    fg="red", font=("Arial", 10, "bold"))
            summary_label.pack(pady=5)
        
        data_frame = tk.Frame(popup)
        data_frame.pack(pady=10, padx=20, fill="both", expand=True)
        
        old_frame = tk.Frame(data_frame)
        old_frame.pack(side="left", fill="both", expand=True, padx=5)
        
        old_data_text = tk.Text(old_frame, height=14, width=50, wrap="none")
        old_data_text.pack(fill="both", expand=True)
        
        new_frame = tk.Frame(data_frame)
        new_frame.pack(side="right", fill="both", expand=True, padx=5)
        
        new_data_text = tk.Text(new_frame, height=14, width=50, wrap="none")
        new_data_text.pack(fill="both", expand=True)
        
        old_content = "Existing Data (Database)\n"
        new_content = "New Data (CSV)\n"
        old_content += "=" * 40 + "\n"
        new_content += "=" * 40 + "\n"
        
        for idx, (field_name, csv_field) in enumerate(fields):
            old_value = str(existing_data[field_name]).strip() if existing_data[field_name] is not None else ''
            new_value = str(new_data[csv_field]).strip() if new_data[csv_field] is not None else ''
            
            old_content += f"{field_name}: {old_value}\n"
            new_content += f"{csv_field}: {new_value}\n"
        
        old_data_text.insert("1.0", old_content)
        new_data_text.insert("1.0", new_content)
        
        old_data_text.tag_config("header", font=("Arial", 10, "bold"))
        new_data_text.tag_config("header", font=("Arial", 10, "bold"))
        
        old_data_text.tag_add("header", "1.0", "1.end")
        new_data_text.tag_add("header", "1.0", "1.end")
        
        old_data_text.config(state="disabled")
        new_data_text.config(state="disabled")
        
        button_frame = tk.Frame(popup)
        button_frame.pack(pady=10)
        
        row1_frame = tk.Frame(button_frame)
        row1_frame.pack(pady=5)
        
        keep_old_btn = tk.Button(row1_frame, text="Keep Old", width=15, height=2, 
                                 command=lambda: self.on_duplicate_choice(popup, 'keep_old'))
        keep_old_btn.pack(side=tk.LEFT, padx=10)
        
        update_new_btn = tk.Button(row1_frame, text="Update New", width=15, height=2,
                                   command=lambda: self.on_duplicate_choice(popup, 'update_new'))
        update_new_btn.pack(side=tk.LEFT, padx=10)
        
        row2_frame = tk.Frame(button_frame)
        row2_frame.pack(pady=5)
        
        keep_old_all_btn = tk.Button(row2_frame, text="Keep Old All", width=15, height=2,
                                     command=lambda: self.on_duplicate_choice(popup, 'keep_old_all'))
        keep_old_all_btn.pack(side=tk.LEFT, padx=10)
        
        update_new_all_btn = tk.Button(row2_frame, text="Update New All", width=15, height=2,
                                       command=lambda: self.on_duplicate_choice(popup, 'update_new_all'))
        update_new_all_btn.pack(side=tk.LEFT, padx=10)
        
        cancel_btn = tk.Button(popup, text="Cancel", width=10, command=lambda: self.on_duplicate_choice(popup, 'cancel'))
        cancel_btn.pack(pady=10)
        
        self.popup_choice = None
        self.root.wait_window(popup)
        
        return self.popup_choice
    
    def on_duplicate_choice(self, popup, choice):
        """Handle user choice from duplicate popup"""
        self.popup_choice = choice
        popup.destroy()
    
    def download_library(self):
        """Download entire library from database to Library.csv"""
        self.log("=" * 50)
        self.log("Starting Library Download...")

        try:
            self.log("Connecting to database...")
            conn, error = self.get_database_connection()
            if error:
                raise Exception(error)
            cursor = conn.cursor()

            try:
                self.log("Querying all library data...")
                query = """
                SELECT
                    [MPN],
                    [Total_Pin],
                    [Mandatory_Accessible_Pin],
                    [Reverse_1],
                    [Reverse_2],
                    [Test_A],
                    [Test_B],
                    [Test_C],
                    [Test_D],
                    [Test_E],
                    [Remark]
                FROM [STORAGESAFEDB].[dbo].[PCBA_ICT_LIBRARY]
                """
                cursor.execute(query)
                rows = cursor.fetchall()

                if not rows:
                    self.log("WARNING: No data found in PCBA_ICT_LIBRARY table")
                    messagebox.showwarning("Warning", "No data found in PCBA_ICT_LIBRARY table")
                    return

                self.log(f"Downloaded {len(rows)} rows from database")

                library_path = os.path.join(os.path.dirname(__file__), 'Library.csv')

                with open(library_path, 'w', newline='', encoding='utf-8') as f:
                    writer = csv.writer(f)
                    writer.writerow(['MPN', 'Total_Pin', 'Mandatory_Accessible_Pin', 'Reverse_1', 'Reverse_2', 'Test_A', 'Test_B', 'Test_C', 'Test_D', 'Test_E', 'Remark'])
                    writer.writerows(rows)

                self.log(f"Library saved to: {library_path}")
                messagebox.showinfo("Success", f"Library downloaded successfully!\n{len(rows)} rows saved to Library.csv")
                self.log("=" * 50)

            except pyodbc.ProgrammingError as e:
                error_msg = str(e)
                if "Invalid object name" in error_msg:
                    self.log(f"ERROR: Table or schema not found - {error_msg}")
                    messagebox.showerror("Database Error", "Table STORAGESAFEDB.dbo.PCBA_ICT_LIBRARY not found. Please verify database and table name.")
                else:
                    self.log(f"ERROR: SQL query failed - {error_msg}")
                    messagebox.showerror("Database Error", f"SQL query failed: {error_msg}")
                raise
            except Exception as e:
                self.log(f"ERROR downloading library: {str(e)}")
                import traceback
                self.log(f"Traceback: {traceback.format_exc()}")
                raise
            finally:
                cursor.close()
                conn.close()
                self.log("Database connection closed")

        except Exception as e:
            self.log(f"ERROR downloading library: {str(e)}")
            import traceback
            self.log(f"Traceback: {traceback.format_exc()}")
            messagebox.showerror("Error", f"Failed to download library: {str(e)}")

if __name__ == "__main__":
    root = tk.Tk()
    app = ICTLibraryGUI(root)
    root.mainloop()
