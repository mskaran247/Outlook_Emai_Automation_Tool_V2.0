import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from tkcalendar import DateEntry
import os
import json
from datetime import datetime, timedelta
import threading
import subprocess
import sys
import csv
import re
import openpyxl
import time
import traceback
import copy
import pythoncom

# --- Color Palette Constants (Fluent Design Inspired) ---
_SIDEBAR_BG = "#E0E0E0"
_SIDEBAR_BTN_NORMAL = "#E0E0E0"
_SIDEBAR_BTN_SELECTED = "#D0D0D0"
_SIDEBAR_TEXT_COLOR = "#333333"
_ACCENT_BLUE = "#0078D4"
_ACCENT_BLUE_HOVER = "#0056B3"
_CONTENT_BG = "#F5F5F5"
_CARD_BG = "#FFFFFF"
_CARD_BORDER = "#E0E0E0"
_NORMAL_TEXT_COLOR = "#333333"
_LIGHT_TEXT_COLOR = "#666666"

def get_base_path():
    if hasattr(sys, '_MEIPASS'):
        return sys._MEIPASS
    else:
        return os.path.dirname(os.path.abspath(__file__))

# --- MODIFIED: Define Application Data Path in C:\ProgramData ---
APP_NAME = "Outlook2ExcelAutomation"
# Get the ProgramData path, default to C:\ProgramData if env var is missing
PROGRAM_DATA_ROOT = os.environ.get("ProgramData", "C:\\ProgramData")
DATA_FOLDER_PATH = os.path.join(PROGRAM_DATA_ROOT, APP_NAME)
# Ensure the directory exists. This might require admin rights if run for the first time.
# The application will attempt to create it.
try:
    if not os.path.exists(DATA_FOLDER_PATH):
        os.makedirs(DATA_FOLDER_PATH, exist_ok=True)
except Exception as e:
    messagebox.showerror("Permission Error", f"Could not create data directory at {DATA_FOLDER_PATH}.\nPlease run this application as an administrator at least once.\n\nError: {e}")
    sys.exit(1)


APP_BASE_DIR = get_base_path()


try:
    from email_processor import EmailProcessor
    from excel_updater import ExcelUpdater
    from job_manager import JobManager
    from logger_config import setup_logger
except ImportError as e:
    print(f"Error importing modules: {e}. Please ensure email_processor.py, excel_updater.py, job_manager.py, and logger_config.py are in the same directory or accessible via PYTHONPATH.")
    # Dummy classes to allow the UI to start even if modules are missing
    class EmailProcessor:
        def __init__(self): print("Warning: EmailProcessor not available.")
        def process_job(self, job): print("Warning: EmailProcessor.process_job not implemented (dummy)."); return "Module not found"
    class ExcelUpdater:
        def __init__(self, *args, **kwargs): print("Warning: ExcelUpdater not available.")
        def update_status(self, *args, **kwargs): print("Warning: ExcelUpdater.update_status not implemented (dummy).")
    class JobManager:
        def __init__(self, data_file): self.jobs = []; self.logs = []
        def get_all_jobs(self): return self.jobs
        def get_job(self, job_id): return next((j for j in self.jobs if j.get('id') == job_id), None)
        def add_job(self, job_data): job_data['id'] = len(self.jobs) + 1; self.jobs.append(job_data)
        def update_job(self, job_id, updates): job = self.get_job(job_id); job.update(updates) if job else None
        def delete_job(self, job_id): self.jobs = [j for j in self.jobs if j.get('id') != job_id]; return True
        def clone_job(self, job_id): pass # Dummy method
        def save_jobs(self): pass
        def add_log_entry(self, entry): self.logs.append(entry)
        def get_all_logs(self): return self.logs
        def clear_logs(self): self.logs.clear()
        def get_job_id_by_name(self, name): return next((j.get('id') for j in self.jobs if j.get('Job Name') == name), None)
        def import_jobs(self, data): return 0
    def setup_logger(log_file, data_path): print("Warning: Logger not available.")

class OutlookAutomationApp:
    def __init__(self, master):
        self.master = master
        master.title("Outlook2Excel Automation By: Mansingh Karan")
        master.geometry("1200x800")

        self.job_manager = JobManager(data_file=os.path.join(DATA_FOLDER_PATH, "jobs.json"))
        self.scheduled_tasks_file = os.path.join(DATA_FOLDER_PATH, "scheduled_tasks.json")
        self.running_jobs_threads = {}
        self.dashboard_column_info = {}
        self.job_management_column_info = {}
        self.scheduled_tasks_column_info = {}

        # --- NEW: Threading locks for thread-safe Excel access ---
        self.excel_locks = {} # Maps Excel file paths to threading.Lock objects
        self.excel_locks_lock = threading.Lock() # A lock to protect the self.excel_locks dictionary itself

        self._create_main_layout()
        self._show_content("dashboard")
        self._load_jobs_to_dashboard()
        self._view_logs()
        self._update_dashboard_kpis()
        self._update_visualize_kpis()

    def _create_main_layout(self):
        style = ttk.Style()
        style.theme_use('clam')
        style.configure('TFrame', background=_CONTENT_BG)
        style.configure('TLabel', background=_CONTENT_BG, foreground=_NORMAL_TEXT_COLOR, font=('Segoe UI', 10))
        style.configure('Sidebar.TFrame', background=_SIDEBAR_BG)
        style.configure('Sidebar.TLabel', background=_SIDEBAR_BG, foreground=_SIDEBAR_TEXT_COLOR, font=('Segoe UI', 12, 'bold'))
        style.configure('Sidebar.TButton',
                        background=_SIDEBAR_BTN_NORMAL,
                        foreground=_SIDEBAR_TEXT_COLOR,
                        font=('Segoe UI', 10, 'bold'),
                        padding=[15, 10],
                        borderwidth=0,
                        focusthickness=0,
                        relief='flat',
                        anchor='w')
        style.map('Sidebar.TButton',
                  background=[('active', _SIDEBAR_BTN_SELECTED), ('disabled', _ACCENT_BLUE)],
                  foreground=[('active', _SIDEBAR_TEXT_COLOR), ('disabled', _CARD_BG)])

        main_frame = ttk.Frame(self.master)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Sidebar
        self.sidebar_frame = ttk.Frame(main_frame, width=200, style='Sidebar.TFrame')
        self.sidebar_frame.pack(side=tk.LEFT, fill=tk.Y)
        self.sidebar_frame.pack_propagate(False)
        ttk.Label(self.sidebar_frame, text="Navigation", style='Sidebar.TLabel', padding=[15, 10], anchor='w').pack(pady=(20, 10), fill=tk.X)

        self.sidebar_buttons = {}
        nav_items = [
            ("Dashboard", "dashboard"),
            ("Job Management", "job_management"),
            ("Scheduler", "scheduler"),
            ("Logs", "logs"),
            ("Excel Tool", "excel_tools"),
            ("Import/Export", "import_export"),
            ("Visualize", "visualize")
        ]
        for text, tab_id in nav_items:
            button = ttk.Button(self.sidebar_frame, text=text, command=lambda t=tab_id: self._show_content(t), style='Sidebar.TButton')
            button.pack(fill=tk.X, pady=2, padx=(15, 10))
            self.sidebar_buttons[tab_id] = button

        # Content area (no notebook, just frames)
        self.content_frame = ttk.Frame(main_frame, padding="15", style='TFrame')
        self.content_frame.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        # Create all content frames
        self.frames = {}
        self.frames["dashboard"] = ttk.Frame(self.content_frame, style='TFrame')
        self.frames["job_management"] = ttk.Frame(self.content_frame, style='TFrame')
        self.frames["scheduler"] = ttk.Frame(self.content_frame, style='TFrame')
        self.frames["logs"] = ttk.Frame(self.content_frame, style='TFrame')
        self.frames["excel_tools"] = ttk.Frame(self.content_frame, style='TFrame')
        self.frames["import_export"] = ttk.Frame(self.content_frame, style='TFrame')
        self.frames["visualize"] = ttk.Frame(self.content_frame, style='TFrame')

        for frame in self.frames.values():
            frame.place(relx=0, rely=0, relwidth=1, relheight=1)
            frame.lower()

        # Initialize content for each frame
        self.dashboard_frame = self.frames["dashboard"]
        self.job_management_frame = self.frames["job_management"]
        self.scheduler_frame = self.frames["scheduler"]
        self.logs_frame = self.frames["logs"]
        self.excel_tools_frame = self.frames["excel_tools"]
        self.import_export_frame = self.frames["import_export"]
        self.visualize_frame = self.frames["visualize"]

        self._create_dashboard_tab()
        self._create_job_management_tab()
        self._create_scheduler_tab()
        self._create_logs_tab()
        self._create_excel_tools_tab()
        self._create_import_export_tab()
        self._create_visualize_tab()

    def _show_content(self, tab_id):
        # Hide all frames
        for frame in self.frames.values():
            frame.lower()
        # Show selected frame
        self.frames[tab_id].lift()
        # Highlight sidebar button
        for btn_id, button_widget in self.sidebar_buttons.items():
            button_widget.state(['!disabled'])
        self.sidebar_buttons[tab_id].state(['disabled'])
        # Optionally refresh content
        if tab_id == "dashboard":
            self._update_dashboard_kpis()
        elif tab_id == "job_management":
            self._load_jobs_to_management_tree()
        elif tab_id == "logs":
            self._view_logs()
        elif tab_id == "scheduler":
            self._on_tab_change_refresh_scheduler_combobox(None)
            self._load_scheduled_tasks_to_treeview()
        elif tab_id == "visualize":
            self._update_visualize_kpis()

    # --- Job Creation/Editing Dialog ---
    def _open_create_job_dialog(self, job_id=None):
        dialog = tk.Toplevel(self.master)
        dialog.title("Create New Job" if job_id is None else "Edit Job")
        dialog.transient(self.master)
        dialog.grab_set()
        dialog.focus_set()

        current_job_data = self.job_manager.get_job(job_id) if job_id else {}

        dialog_frame = ttk.Frame(dialog, padding="15", style='TFrame')
        dialog_frame.pack(fill=tk.BOTH, expand=True)

        job_vars = {}
        # *** MODIFIED: Combined Excel Path/Name and ensured Account Email persists ***
        fields = [
            ("Job Name:", "Job Name", "entry", {"width": 40}),
            ("Outlook Account Email (optional):", "Account Email", "entry", {"width": 40}),
            ("Sender Address:", "Sender Address", "entry", {"width": 40}),
            ("Subject Contains:", "Subject Contains", "entry", {"width": 40}),
            ("Body Contains:", "Body Contains", "entry", {"width": 40}),
            ("Attachment Match String (optional):", "Attachment Match", "entry", {"width": 40}),
            ("Folder Name (e.g., Inbox, Inbox/IMP):", "Folder Name", "entry", {"width": 40}),
            ("Date Selection:", "Date Selection", "combobox", {"values": ["All Dates", "Current Date", "Previous Date", "Last 7 days", "Last 30 days"], "width": 37}),
            ("Excel File Path:", "Excel File Path", "entry_browse", {"width": 40, "browse_type": "file"}),
            ("Header (e.g., Jenkins Backup):", "Status Column Header", "entry", {"width": 40}),
            ("Status (e.g., Success, Failed):", "Status Value", "entry", {"width": 40}),
            ("Status Update Cell (e.g., A1):", "Status Value Cell", "entry", {"width": 40}),
            ("Group Name:", "Group", "entry", {"width": 40}),
        ]

        row = 0
        for label_text, key, widget_type, widget_options in fields:
            ttk.Label(dialog_frame, text=label_text, style='TLabel').grid(row=row, column=0, sticky=tk.W, pady=2, padx=5)
            if widget_type == "entry":
                var = tk.StringVar(value=current_job_data.get(key, ''))
                entry = ttk.Entry(dialog_frame, textvariable=var, **widget_options)
                entry.grid(row=row, column=1, sticky=tk.EW, pady=2, padx=5)
                job_vars[key] = var
            elif widget_type == "entry_browse":
                var = tk.StringVar(value=current_job_data.get(key, ''))
                entry = ttk.Entry(dialog_frame, textvariable=var, width=widget_options.get("width", 40))
                entry.grid(row=row, column=1, sticky=tk.EW, pady=2, padx=5)
                browse_button = ttk.Button(dialog_frame, text="Browse...", style='ActionButton.TButton')
                if widget_options.get("browse_type") == "directory":
                    browse_button.config(command=lambda e=entry: self._browse_directory(e))
                elif widget_options.get("browse_type") == "file":
                    browse_button.config(command=lambda e=entry: self._browse_file(e, [("Excel files", "*.xlsx *.xls")]))
                browse_button.grid(row=row, column=2, padx=5)
                job_vars[key] = var
            elif widget_type == "combobox":
                var = tk.StringVar(value=current_job_data.get(key, widget_options["values"][0]))
                cb = ttk.Combobox(dialog_frame, textvariable=var, values=widget_options["values"], width=widget_options["width"], state="readonly")
                cb.grid(row=row, column=1, sticky=tk.EW, pady=2, padx=5)
                job_vars[key] = var
            row += 1

        def save_job():
            job_data = {key: var.get().strip() for key, var in job_vars.items()}
            # *** MODIFIED: "Account Email" is no longer in this list, so it will be saved even if empty ***
            for k in ["Sender Address", "Body Contains", "Attachment Match", "Folder Name", "Group"]:
                if not job_data.get(k): # Use .get() for safety
                    job_data.pop(k, None)
            
            if not job_data.get("Job Name"):
                messagebox.showerror("Validation Error", "Job Name is required.", parent=dialog)
                return
            if not job_data.get("Subject Contains"):
                messagebox.showerror("Validation Error", "Subject Contains is required.", parent=dialog)
                return
            if not job_data.get("Excel File Path"):
                messagebox.showerror("Validation Error", "Excel File Path is required.", parent=dialog)
                return

            try:
                if job_id is None:
                    self.job_manager.add_job(job_data)
                else:
                    self.job_manager.update_job(job_id, job_data)
                self.job_manager.save_jobs()
                self._refresh_all_job_views()
                dialog.destroy()
            except Exception as e:
                messagebox.showerror("Error", f"Failed to save job: {e}", parent=dialog)

        save_button = ttk.Button(dialog_frame, text="Save Job", command=save_job, style='ActionButton.TButton')
        save_button.grid(row=row, column=0, columnspan=3, pady=10)
        dialog_frame.columnconfigure(1, weight=1)

    # --- Other methods of OutlookAutomationApp class...
    # (The rest of the file remains the same as your previously corrected version)
    # ... (self._create_dashboard_tab, self._execute_job, etc.)
    # I am omitting the rest of the file for brevity as no other changes are needed in it.
    # Just replace the _open_create_job_dialog method with the one above.
    def _create_dashboard_tab(self):
        # Custom styles for KPI cards
        style = ttk.Style()
        style.configure('KPI.TFrame', background='#ffffff', relief='flat', borderwidth=0)
        style.configure('KPI-Total.TFrame', background='#0078D4', relief='flat', borderwidth=0)
        style.configure('KPI-Running.TFrame', background='#28a745', relief='flat', borderwidth=0)
        style.configure('KPI-Completed.TFrame', background='#17a2b8', relief='flat', borderwidth=0)
        style.configure('KPI-Failed.TFrame', background='#dc3545', relief='flat', borderwidth=0)
        style.configure('KPI-Scheduled.TFrame', background='#ffc107', relief='flat', borderwidth=0)
        style.configure('KPI-Pending.TFrame', background='#6c757d', relief='flat', borderwidth=0)
        style.configure('KPI.Label', background='#ffffff', foreground='#333333', font=('Segoe UI', 11, 'bold'))
        style.configure('KPI.Value', background='#ffffff', foreground='#222222', font=('Segoe UI', 22, 'bold'))

        # KPI color mapping
        kpi_style_map = {
            "total_jobs": "KPI-Total.TFrame",
            "running_jobs": "KPI-Running.TFrame",
            "completed_jobs": "KPI-Completed.TFrame",
            "failed_jobs": "KPI-Failed.TFrame",
            "scheduled_jobs": "KPI-Scheduled.TFrame",
            "pending_jobs": "KPI-Pending.TFrame"
        }

        self.kpi_frame = ttk.Frame(self.dashboard_frame, padding="10", style='TFrame')
        self.kpi_frame.pack(fill=tk.X, pady=(0, 15))

        self.kpi_labels = {}

        kpi_defs = [
            ("Total Jobs", "total_jobs"),
            ("Running Jobs", "running_jobs"),
            ("Completed Jobs", "completed_jobs"),
            ("Failed Jobs", "failed_jobs"),
            ("Scheduled Jobs", "scheduled_jobs"),
            ("Pending Jobs", "pending_jobs")
        ]

        for i, (title, key) in enumerate(kpi_defs):
            card = ttk.Frame(self.kpi_frame, style=kpi_style_map[key], padding=(20, 15, 20, 15))
            card.grid(row=0, column=i, padx=12, pady=8, sticky="nsew")
            self.kpi_frame.grid_columnconfigure(i, weight=1)

            # Create unique styles for each label/value
            label_style = f"KPI-{key}.Label.TLabel"
            value_style = f"KPI-{key}.Value.TLabel"
            style.configure(label_style, background=style.lookup(kpi_style_map[key], 'background'), foreground="#ffffff", font=('Segoe UI', 11, 'bold'))
            style.configure(value_style, background=style.lookup(kpi_style_map[key], 'background'), foreground="#ffffff", font=('Segoe UI', 28, 'bold'))

            ttk.Label(card, text=title, style=label_style).pack(anchor='w')
            value_label = ttk.Label(card, text="0", style=value_style)
            value_label.pack(anchor='w', pady=(8,0))
            self.kpi_labels[key] = value_label

            card.config(borderwidth=1, relief='ridge')


        # Control Frame for Search, Group By, and Action Buttons
        control_frame = ttk.Frame(self.dashboard_frame, padding="5", style='TFrame')
        control_frame.pack(fill=tk.X, pady=(0, 10))

        ttk.Label(control_frame, text="Search Job:", style='TLabel').pack(side=tk.LEFT, padx=(0, 5))
        self.dashboard_search_entry = ttk.Entry(control_frame, width=30)
        self.dashboard_search_entry.pack(side=tk.LEFT, padx=5)
        self.dashboard_search_entry.bind("<KeyRelease>", self._filter_jobs_dashboard)

        ttk.Label(control_frame, text="Group By:", style='TLabel').pack(side=tk.LEFT, padx=(20, 5))
        self.dashboard_group_combobox = ttk.Combobox(control_frame, values=["All Groups"] + self._get_unique_groups(), state="readonly")
        self.dashboard_group_combobox.set("All Groups")
        self.dashboard_group_combobox.pack(side=tk.LEFT, padx=5)
        self.dashboard_group_combobox.bind("<<ComboboxSelected>>", self._filter_jobs_dashboard)

        ttk.Button(control_frame, text="Select Columns", command=lambda: self._open_column_selection_dialog(self.dashboard_job_tree, "dashboard"), style='ActionButton.TButton').pack(side=tk.LEFT, padx=(20,5))

        ttk.Button(control_frame, text="Run All Jobs", command=self._run_all_jobs, style='ActionButton.TButton').pack(side=tk.RIGHT, padx=5)
        ttk.Button(control_frame, text="Run Selected Jobs", command=self._run_selected_jobs_dashboard, style='ActionButton.TButton').pack(side=tk.RIGHT, padx=5)
        ttk.Button(control_frame, text="Stop Selected Jobs", command=self._stop_selected_jobs_dashboard, style='ActionButton.TButton').pack(side=tk.RIGHT, padx=5)


        # Treeview for jobs in Dashboard
        dashboard_cols = ("ID", "Job Name", "Sender", "Subject", "Folder", "Excel", "Status Header Cell", "Status Value Cell", "Group", "Last Run", "Status")
        self.dashboard_job_tree = ttk.Treeview(self.dashboard_frame, columns=dashboard_cols, show="headings")
        self.dashboard_job_tree.pack(fill=tk.BOTH, expand=True)

        default_widths = {
            "ID": 30, "Job Name": 120, "Sender": 150, "Subject": 150, "Folder": 100, 
            "Excel": 200, "Status Header Cell": 120, "Status Value Cell": 120, 
            "Group": 80, "Last Run": 120, "Status": 80
        }
        for col_id in dashboard_cols:
            self.dashboard_column_info[col_id] = {'text': col_id, 'width': default_widths.get(col_id, 100), 'visible': True}
            
            self.dashboard_job_tree.heading(col_id, text=col_id, anchor=tk.W, command=lambda c=col_id: self._sort_treeview_column(self.dashboard_job_tree, c))
            self.dashboard_job_tree.column(col_id, width=self.dashboard_column_info[col_id]['width'], 
                                           stretch=tk.NO if col_id in ["ID", "Status"] else tk.YES,
                                           minwidth=20 if self.dashboard_column_info[col_id]['visible'] else 0)


        self.dashboard_job_tree.bind("<Double-1>", self._on_job_double_click)
        self._create_job_context_menu(self.dashboard_job_tree)
    
    def _update_dashboard_kpis(self):
        all_jobs = self.job_manager.get_all_jobs()
        total_jobs = len(all_jobs)
        running_jobs = sum(1 for job in all_jobs if job.get('last_run_status') == 'Running')
        completed_jobs = sum(1 for job in all_jobs if job.get('last_run_status') == 'Success')
        failed_jobs = sum(1 for job in all_jobs if job.get('last_run_status') == 'Failed')
        stopped_jobs = sum(1 for job in all_jobs if job.get('last_run_status') == 'Stopped') # Consider stopped as a status
        
        # Calculate pending jobs (not running, not completed, not failed, not stopped)
        pending_jobs = total_jobs - running_jobs - completed_jobs - failed_jobs - stopped_jobs
        # Ensure pending is not negative
        pending_jobs = max(0, pending_jobs) 

        scheduled_jobs = len(self._load_scheduled_tasks())

        self.kpi_labels["total_jobs"].config(text=str(total_jobs))
        self.kpi_labels["running_jobs"].config(text=str(running_jobs))
        self.kpi_labels["completed_jobs"].config(text=str(completed_jobs))
        self.kpi_labels["failed_jobs"].config(text=str(failed_jobs))
        self.kpi_labels["scheduled_jobs"].config(text=str(scheduled_jobs))
        self.kpi_labels["pending_jobs"].config(text=str(pending_jobs))

        # Schedule the next update
        self.master.after(5000, self._update_dashboard_kpis) # Update every 5 seconds

    def _filter_jobs_dashboard(self, event=None):
        search_term = self.dashboard_search_entry.get().lower()
        selected_group = self.dashboard_group_combobox.get()
        self._load_jobs_to_dashboard(search_term, selected_group)

    def _load_jobs_to_dashboard(self, search_term="", group_filter="All Groups"):
        for item in self.dashboard_job_tree.get_children():
            self.dashboard_job_tree.delete(item)

        jobs_to_display = []
        for job in self.job_manager.get_all_jobs():
            matches_search = False
            search_data = f"{job.get('Job Name', '')} {job.get('Sender Address', '')} {job.get('Subject Contains', '')} {job.get('Folder Name', '')} {job.get('Group', '')}".lower()
            if search_term in search_data:
                matches_search = True
            
            matches_group = (group_filter == "All Groups" or job.get('Group', 'No Group') == group_filter)

            if matches_search and matches_group:
                jobs_to_display.append(job)

        for job in jobs_to_display:
            values_for_row = []
            for col_id in self.dashboard_job_tree['columns']:
                if col_id == "ID":
                    values_for_row.append(job['id'])
                elif col_id == "Job Name":
                    values_for_row.append(job['Job Name'])
                elif col_id == "Sender":
                    values_for_row.append(job.get('Sender Address', ''))
                elif col_id == "Subject":
                    values_for_row.append(job.get('Subject Contains', ''))
                elif col_id == "Folder":
                    values_for_row.append(job.get('Folder Name', ''))
                elif col_id == "Excel":
                    # *** MODIFIED: Use the single full path field ***
                    excel_full_path = job.get('Excel File Path', '')
                    values_for_row.append(excel_full_path)
                elif col_id == "Status Header Cell":
                    values_for_row.append(job.get('Status Column Header', ''))
                elif col_id == "Status Value Cell":
                    values_for_row.append(job.get('Status Value Cell', ''))
                elif col_id == "Group":
                    values_for_row.append(job.get('Group', 'No Group'))
                elif col_id == "Last Run":
                    values_for_row.append(job.get('last_run_time', 'N/A'))
                elif col_id == "Status":
                    values_for_row.append(job.get('last_run_status', 'Ready'))
                else:
                    values_for_row.append("")
            
            self.dashboard_job_tree.insert("", tk.END, iid=job['id'], values=values_for_row)
        
        self.dashboard_group_combobox['values'] = ["All Groups"] + self._get_unique_groups()
        self._apply_column_visibility_settings(self.dashboard_job_tree, self.dashboard_column_info)

    def _sort_treeview_column(self, tree, col_id):
        data = [(tree.set(child, col_id), child) for child in tree.get_children('')]
        
        column_text = tree.heading(col_id, "text").replace(" ▲", "").replace(" ▼", "")

        if col_id == "ID":
            data.sort(key=lambda x: int(x[0]) if str(x[0]).isdigit() else 0)
        elif col_id == "Last Run":
            data.sort(key=lambda x: datetime.strptime(x[0], '%Y-%m-%d %H:%M:%S') if x[0] != 'N/A' else datetime.min)
        else:
            data.sort(key=lambda x: str(x[0]).lower())

        current_heading_text = tree.heading(col_id, "text")
        if " ▲" in current_heading_text:
            data.reverse()
            tree.heading(col_id, text=column_text + " ▼")
        else:
            for c in tree['columns']:
                if c != col_id:
                    tree.heading(c, text=tree.heading(c, "text").replace(" ▲", "").replace(" ▼", ""))
            tree.heading(col_id, text=column_text + " ▲")

        for item in tree.get_children(''):
            tree.delete(item)

        for item_value, iid in data:
            original_values = tree.item(iid, 'values')
            tree.insert('', 'end', iid=iid, values=original_values)

    def _run_all_jobs(self):
        if not messagebox.askyesno("Confirm Run All", "Are you sure you want to run ALL configured jobs?", parent=self.master):
            return
        
        all_jobs = self.job_manager.get_all_jobs()
        if not all_jobs:
            messagebox.showinfo("No Jobs", "No jobs configured to run.", parent=self.master)
            return

        for job in all_jobs:
            self._run_job_in_thread(job['id'])
        messagebox.showinfo("Jobs Started", f"Attempting to start {len(all_jobs)} jobs. Check logs for details.", parent=self.master)

    def _run_selected_jobs_dashboard(self):
        selected_job_ids = self._get_selected_job_ids_from_tree(self.dashboard_job_tree)
        if not selected_job_ids:
            messagebox.showinfo("No Selection", "Please select one or more jobs to run.", parent=self.master)
            return
        
        for job_id in selected_job_ids:
            self._run_job_in_thread(job_id)
        messagebox.showinfo("Jobs Started", f"Attempting to start {len(selected_job_ids)} selected jobs. Check logs for details.", parent=self.master)

    def _stop_selected_jobs_dashboard(self):
        selected_job_ids = self._get_selected_job_ids_from_tree(self.dashboard_job_tree)
        if not selected_job_ids:
            messagebox.showinfo("No Selection", "Please select one or more jobs to stop.", parent=self.master)
            return
        
        stopped_count = 0
        for job_id in selected_job_ids:
            if self._stop_job(job_id):
                stopped_count += 1
        
        if stopped_count > 0:
            messagebox.showinfo("Jobs Stopped", f"Attempted to stop {stopped_count} job(s). Please note, jobs stop gracefully after current operation.", parent=self.master)
        else:
            messagebox.showinfo("No Running Jobs", "Selected jobs are not currently running.", parent=self.master)

    def _get_selected_job_ids_from_tree(self, tree_widget):
        selected_items = tree_widget.selection()
        job_ids = []
        for item_iid in selected_items:
            try:
                job_ids.append(int(item_iid))
            except (ValueError, IndexError):
                pass
        return job_ids

    # --- Job Management Tab Content ---
    def _create_job_management_tab(self):
        control_frame = ttk.Frame(self.job_management_frame, padding="5", style='TFrame')
        control_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Button(control_frame, text="Create New Job", command=self._open_create_job_dialog, style='ActionButton.TButton').pack(side=tk.LEFT, padx=5)
        
        ttk.Button(control_frame, text="Select Columns", command=lambda: self._open_column_selection_dialog(self.job_management_tree, "job_management"), style='ActionButton.TButton').pack(side=tk.RIGHT, padx=5)

        ttk.Label(self.job_management_frame, text="Manage Jobs: (Double-click to Edit, Right-click for options)", style='TLabel', font=('Segoe UI', 10, 'italic')).pack(pady=(10,5), anchor='w')
        
        management_cols = ("ID", "Job Name", "Sender", "Subject", "Folder", "Excel", "Status Header Cell", "Status Value Cell", "Group", "Last Run", "Status")
        self.job_management_tree = ttk.Treeview(self.job_management_frame, columns=management_cols, show="headings")
        self.job_management_tree.pack(fill=tk.BOTH, expand=True)

        management_widths = {
            "ID": 30, "Job Name": 150, "Sender": 150, "Subject": 150, "Folder": 100, 
            "Excel": 200, "Status Header Cell": 120, "Status Value Cell": 120, 
            "Group": 80, "Last Run": 120, "Status": 80
        }
        for col_id in management_cols:
            self.job_management_column_info[col_id] = {'text': col_id, 'width': management_widths.get(col_id, 100), 'visible': True}
            
            self.job_management_tree.heading(col_id, text=col_id, anchor=tk.W, command=lambda c=col_id: self._sort_treeview_column(self.job_management_tree, c))
            self.job_management_tree.column(col_id, width=self.job_management_column_info[col_id]['width'], 
                                            stretch=tk.NO if col_id in ["ID", "Status"] else tk.YES,
                                            minwidth=20 if self.job_management_column_info[col_id]['visible'] else 0)

        self.job_management_tree.bind("<Double-1>", self._on_job_double_click)
        self._create_job_context_menu(self.job_management_tree)
        self._load_jobs_to_management_tree()

    def _load_jobs_to_management_tree(self):
        for item in self.job_management_tree.get_children():
            self.job_management_tree.delete(item)
        
        for job in self.job_manager.get_all_jobs():
            values_for_row = []
            for col_id in self.job_management_tree['columns']:
                if col_id == "ID":
                    values_for_row.append(job['id'])
                elif col_id == "Job Name":
                    values_for_row.append(job['Job Name'])
                elif col_id == "Sender":
                    values_for_row.append(job.get('Sender Address', ''))
                elif col_id == "Subject":
                    values_for_row.append(job.get('Subject Contains', ''))
                elif col_id == "Folder":
                    values_for_row.append(job.get('Folder Name', ''))
                elif col_id == "Excel":
                    # *** MODIFIED: Use the single full path field ***
                    excel_full_path = job.get('Excel File Path', '')
                    values_for_row.append(excel_full_path)
                elif col_id == "Status Header Cell":
                    values_for_row.append(job.get('Status Column Header', ''))
                elif col_id == "Status Value Cell":
                    values_for_row.append(job.get('Status Value Cell', ''))
                elif col_id == "Group":
                    values_for_row.append(job.get('Group', 'No Group'))
                elif col_id == "Last Run":
                    values_for_row.append(job.get('last_run_time', 'N/A'))
                elif col_id == "Status":
                    values_for_row.append(job.get('last_run_status', 'Ready'))
                else:
                    values_for_row.append("")
            self.job_management_tree.insert("", tk.END, iid=job['id'], values=values_for_row)
        self._apply_column_visibility_settings(self.job_management_tree, self.job_management_column_info)

    def _open_column_selection_dialog(self, tree_widget, tree_type):
        dialog = tk.Toplevel(self.master)
        dialog.title("Select Columns")
        dialog.transient(self.master)
        dialog.grab_set()

        if tree_type == "dashboard":
            column_info_dict = self.dashboard_column_info
        elif tree_type == "job_management":
            column_info_dict = self.job_management_column_info
        elif tree_type == "scheduled_tasks":
            column_info_dict = self.scheduled_tasks_column_info
        else:
            return

        check_vars = {}
        column_ids = list(column_info_dict.keys())

        for i, col_id in enumerate(column_ids):
            col_text = column_info_dict[col_id]['text']
            
            var = tk.BooleanVar(value=column_info_dict[col_id]['visible'])
            check_vars[col_id] = var
            
            cb = ttk.Checkbutton(dialog, text=col_text, variable=var, style='TCheckbutton')
            cb.grid(row=i // 3, column=i % 3, sticky=tk.W, padx=10, pady=5)

        def apply_selection():
            for col_id, var in check_vars.items():
                is_visible = var.get()
                column_info_dict[col_id]['visible'] = is_visible

                if is_visible:
                    tree_widget.column(col_id, width=column_info_dict[col_id]['width'], minwidth=20, stretch=tk.YES)
                else:
                    tree_widget.column(col_id, width=0, minwidth=0, stretch=tk.NO)
            dialog.destroy()

        ttk.Button(dialog, text="Apply", command=apply_selection, style='ActionButton.TButton').grid(row=(len(column_ids) // 3) + 1, columnspan=3, pady=10)
        dialog.protocol("WM_DELETE_WINDOW", apply_selection)

        self._apply_column_visibility_settings(tree_widget, column_info_dict)

    def _apply_column_visibility_settings(self, tree_widget, column_info_dict):
        for col_id, info in column_info_dict.items():
            if info['visible']:
                tree_widget.column(col_id, width=info['width'], minwidth=20, stretch=tk.YES)
            else:
                tree_widget.column(col_id, width=0, minwidth=0, stretch=tk.NO)

    # --- Logs Tab Content ---
    def _create_logs_tab(self):
        log_controls_frame = ttk.Frame(self.logs_frame, style='TFrame')
        log_controls_frame.pack(fill=tk.X, pady=(0, 5))

        ttk.Label(log_controls_frame, text="Filter Job:", style='TLabel').pack(side=tk.LEFT, padx=(0, 5))
        self.log_job_filter_combobox = ttk.Combobox(log_controls_frame, values=["All Jobs"] + [job['Job Name'] for job in self.job_manager.get_all_jobs()], state="readonly")
        self.log_job_filter_combobox.set("All Jobs")
        self.log_job_filter_combobox.pack(side=tk.LEFT, padx=5)
        self.log_job_filter_combobox.bind("<<ComboboxSelected>>", self._view_logs)

        ttk.Label(log_controls_frame, text="Filter Date:", style='TLabel').pack(side=tk.LEFT, padx=(20, 5))
        self.log_date_filter_combobox = ttk.Combobox(log_controls_frame, values=["All Dates", "Today", "Previous Date", "Last 7 Days", "Last 30 Days"], state="readonly")
        self.log_date_filter_combobox.set("All Dates")
        self.log_date_filter_combobox.pack(side=tk.LEFT, padx=5)
        self.log_date_filter_combobox.bind("<<ComboboxSelected>>", self._view_logs)

        ttk.Button(log_controls_frame, text="Refresh Logs", command=self._view_logs, style='ActionButton.TButton').pack(side=tk.LEFT, padx=5)
        
        # --- NEW: Clear Logs Button ---
        ttk.Button(log_controls_frame, text="Clear Logs", command=self._clear_logs, style='ActionButton.TButton').pack(side=tk.LEFT, padx=5)

        ttk.Button(log_controls_frame, text="Export Logs (CSV)", command=lambda: self._export_data("logs", "csv"), style='ActionButton.TButton').pack(side=tk.RIGHT, padx=5)
        ttk.Button(log_controls_frame, text="Export Logs (JSON)", command=lambda: self._export_data("logs", "json"), style='ActionButton.TButton').pack(side=tk.RIGHT, padx=5)

        self.log_text = tk.Text(self.logs_frame, wrap=tk.WORD, state=tk.DISABLED, height=10, font=('Consolas', 9))
        self.log_text.pack(fill=tk.BOTH, expand=True)

    # --- Modernized Scheduler Tab Layout ---
    # --- MODERNIZED SCHEDULER SECTION (UPDATED FOR CSV & BACKGROUND RUN) ---
    # --- FIXED SCHEDULER SECTION ---
    def _create_scheduler_tab(self):
        """Modernized Scheduler Tab with subfolder and CSV export/import fixed."""
        search_card = ttk.LabelFrame(self.scheduler_frame, text="1. Select a Job to Schedule", padding="15")
        search_card.pack(fill=tk.X, pady=(0, 15))

        search_inner = ttk.Frame(search_card)
        search_inner.pack(fill=tk.X)

        ttk.Label(search_inner, text="Search Job:").pack(side=tk.LEFT, padx=5)
        self.sched_search_var = tk.StringVar()
        self.sched_search_entry = ttk.Entry(search_inner, textvariable=self.sched_search_var, width=25)
        self.sched_search_entry.pack(side=tk.LEFT, padx=5)
        self.sched_search_entry.bind("<KeyRelease>", self._filter_scheduler_job_list)

        self.scheduler_job_combobox = ttk.Combobox(search_inner, state="readonly", width=30)
        self.scheduler_job_combobox.pack(side=tk.LEFT, padx=10)
        
        ttk.Button(search_inner, text="Schedule Job", 
                   command=self._open_scheduler_dialog_for_selected).pack(side=tk.LEFT, padx=5)

        # Requirement: Export/Import functionality
        ttk.Button(search_inner, text="Import CSV", command=self._import_tasks_from_csv).pack(side=tk.RIGHT, padx=5)
        ttk.Button(search_inner, text="Export CSV", command=self._export_tasks_to_csv).pack(side=tk.RIGHT, padx=5)

        task_mgmt_frame = ttk.Frame(self.scheduler_frame)
        task_mgmt_frame.pack(fill=tk.BOTH, expand=True)

        header_actions = ttk.Frame(task_mgmt_frame)
        header_actions.pack(fill=tk.X, pady=(0, 10))

        # Folder updated to "Outlook2Excel Jobs"
        ttk.Label(header_actions, text=r"Scheduled Tasks Library: \Outlook2Excel Jobs", 
                  font=('Segoe UI', 10, 'bold')).pack(side=tk.LEFT)
        
        ttk.Button(header_actions, text="Refresh", command=self._load_scheduled_tasks_to_treeview).pack(side=tk.RIGHT, padx=5)
        ttk.Button(header_actions, text="Delete Selected", command=self._delete_multiple_tasks).pack(side=tk.RIGHT, padx=5)

        scheduled_cols = ("Task Name", "Job Name", "Frequency", "Next Run", "Mode")
        self.scheduled_tasks_tree = ttk.Treeview(task_mgmt_frame, columns=scheduled_cols, show="headings", selectmode="extended")
        
        for col in scheduled_cols:
            self.scheduled_tasks_tree.heading(col, text=col, anchor=tk.W)
            self.scheduled_tasks_tree.column(col, width=150, stretch=tk.YES)
            
        self.scheduled_tasks_tree.pack(fill=tk.BOTH, expand=True)
        self._create_scheduled_task_context_menu(self.scheduled_tasks_tree)

    def _schedule_job_dialog(self, job_id, task_name=None):
        """Ensures tasks are created in the subfolder and uses pythonw.exe for background."""
        job = self.job_manager.get_job(job_id)
        if not job: return

        dialog = tk.Toplevel(self.master)
        dialog.title("Schedule Settings")
        dialog.geometry("500x550")
        dialog.grab_set()

        dialog_frame = ttk.Frame(dialog, padding="20")
        dialog_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(dialog_frame, text="Task Name:").pack(anchor=tk.W)
        t_name_var = tk.StringVar(value=task_name if task_name else f"Job_{job_id}_{int(time.time())}")
        ttk.Entry(dialog_frame, textvariable=t_name_var).pack(fill=tk.X, pady=5)

        bg_run_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(dialog_frame, text="Run in Background (No Terminal Window)", variable=bg_run_var).pack(anchor=tk.W, pady=10)

        ttk.Label(dialog_frame, text="Frequency:").pack(anchor=tk.W)
        freq_var = ttk.Combobox(dialog_frame, values=["Daily", "Weekly", "Monthly"], state="readonly")
        freq_var.set("Daily")
        freq_var.pack(fill=tk.X, pady=5)

        ttk.Label(dialog_frame, text="Start Time (HH:MM):").pack(anchor=tk.W)
        t_time_var = tk.StringVar(value=datetime.now().strftime("%H:%M"))
        ttk.Entry(dialog_frame, textvariable=t_time_var).pack(fill=tk.X, pady=5)

        def save_task():
            # Requirement: Create in specific subfolder
            # Leading backslash is required for folder nesting
            full_task_path = f"\\Outlook2Excel Jobs\\{t_name_var.get()}"
            
            # Requirement: Background logic
            py_exe = sys.executable.replace("python.exe", "pythonw.exe") if bg_run_var.get() else sys.executable
            runner = os.path.join(APP_BASE_DIR, "runner_script.py")
            cmd_tr = f'"{py_exe}" "{runner}" --run-job {job_id}'

            try:
                sch_cmd = [
                    'schtasks', '/create', '/tn', full_task_path, 
                    '/tr', cmd_tr, '/sc', freq_var.get().lower(), 
                    '/st', t_time_var.get(), '/f'
                ]
                
                # Creation flag ensures no window pops up during command execution
                result = subprocess.run(sch_cmd, capture_output=True, text=True, creationflags=subprocess.CREATE_NO_WINDOW)
                
                if result.returncode == 0:
                    mode = "Background" if bg_run_var.get() else "Window"
                    self._save_task_to_csv_local(t_name_var.get(), job_id, job['Job Name'], freq_var.get(), t_time_var.get(), mode)
                    self._load_scheduled_tasks_to_treeview()
                    dialog.destroy()
                    messagebox.showinfo("Success", "Task created in \\Outlook2Excel Jobs")
                else:
                    messagebox.showerror("Windows Error", result.stderr)
            except Exception as e:
                messagebox.showerror("Error", str(e))

        ttk.Button(dialog_frame, text="Confirm Schedule", command=save_task).pack(pady=20)

    # --- UPDATED EXPORT/IMPORT LOGIC ---
    def _save_task_to_csv_local(self, name, job_id, job_name, freq, time_str, mode):
        """Saves scheduling data to the application data directory CSV."""
        csv_file = os.path.join(DATA_FOLDER_PATH, "scheduled_tasks.csv")
        fieldnames = ['Task Name', 'Job ID', 'Job Name', 'Frequency', 'Time', 'Mode']
        
        tasks = []
        if os.path.exists(csv_file):
            with open(csv_file, 'r', newline='', encoding='utf-8') as f:
                tasks = list(csv.DictReader(f))
        
        # Remove duplicates
        tasks = [t for t in tasks if t['Task Name'] != name]
        tasks.append({
            'Task Name': name, 'Job ID': job_id, 'Job Name': job_name,
            'Frequency': freq, 'Time': time_str, 'Mode': mode
        })

        with open(csv_file, 'w', newline='', encoding='utf-8') as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()
            writer.writerows(tasks)

    def _export_tasks_to_csv(self):
        """Fixed Export: Copies the local database to a user-specified location."""
        source_csv = os.path.join(DATA_FOLDER_PATH, "scheduled_tasks.csv")
        
        if not os.path.exists(source_csv) or os.path.getsize(source_csv) == 0:
            messagebox.showwarning("Export Error", "No scheduled tasks found to export.")
            return

        target_file = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV files", "*.csv")],
            initialfile="Outlook2Excel_Tasks.csv"
        )
        
        if target_file:
            try:
                import shutil
                shutil.copy2(source_csv, target_file)
                messagebox.showinfo("Export Successful", f"Tasks exported to:\n{target_file}")
            except Exception as e:
                messagebox.showerror("Export Failed", str(e))

    def _import_tasks_from_csv(self):
        """Imports tasks from CSV and registers them in the Windows Task Scheduler."""
        import_path = filedialog.askopenfilename(filetypes=[("CSV files", "*.csv")])
        if not import_path: return

        try:
            with open(import_path, 'r', encoding='utf-8') as f:
                reader = csv.DictReader(f)
                count = 0
                for row in reader:
                    # Sync with Windows Task Scheduler subfolder
                    full_path = f"\\Outlook2Excel Jobs\\{row['Task Name']}"
                    py = sys.executable.replace("python.exe", "pythonw.exe") if row['Mode'] == "Background" else sys.executable
                    runner = os.path.join(APP_BASE_DIR, "runner_script.py")
                    cmd = f'"{py}" "{runner}" --run-job {row["Job ID"]}'
                    
                    sch_cmd = ['schtasks', '/create', '/tn', full_path, '/tr', cmd, '/sc', row['Frequency'].lower(), '/st', row['Time'], '/f']
                    subprocess.run(sch_cmd, creationflags=subprocess.CREATE_NO_WINDOW)
                    
                    # Update local database
                    self._save_task_to_csv_local(row['Task Name'], row['Job ID'], row['Job Name'], row['Frequency'], row['Time'], row['Mode'])
                    count += 1
            
            self._load_scheduled_tasks_to_treeview()
            messagebox.showinfo("Import Complete", f"Successfully imported {count} tasks.")
        except Exception as e:
            messagebox.showerror("Import Error", f"Failed to process CSV: {e}")

    # def _register_task_in_windows(self, row):
    #     full_path = f"\\Outlook2Excel Jobs\\{row['Task Name']}"
    #     py = sys.executable.replace("python.exe", "pythonw.exe") if row['Mode'] == "Background" else sys.executable
    #     runner = os.path.join(APP_BASE_DIR, "runner_script.py")
    #     cmd = f'"{py}" "{runner}" --run-job {row["Job ID"]}'
    #     fmt_date = datetime.strptime(row['Date'], '%Y-%m-%d').strftime('%m/%d/%Y')
    #     subprocess.run(['schtasks', '/create', '/tn', full_path, '/tr', cmd, '/sc', row['Frequency'].lower(), '/st', row['Time'], '/sd', fmt_date, '/f'], creationflags=subprocess.CREATE_NO_WINDOW) 

    # --- Search Logic ---
    def _filter_scheduler_job_list(self, event=None):
        search_term = self.sched_search_var.get().lower()
        all_jobs = [job['Job Name'] for job in self.job_manager.get_all_jobs()]
        filtered = [name for name in all_jobs if search_term in name.lower()]
        self.scheduler_job_combobox['values'] = sorted(filtered)
        if filtered:
            self.scheduler_job_combobox.current(0)
        else:
            self.scheduler_job_combobox.set("")

    # --- Multi-Delete Logic ---
    def _delete_multiple_tasks(self):
        selected_items = self.scheduled_tasks_tree.selection()
        if not selected_items:
            messagebox.showwarning("Selection Error", "Please select one or more tasks to delete.", parent=self.master)
            return

        confirm = messagebox.askyesno("Confirm Bulk Delete", 
                                     f"Are you sure you want to delete {len(selected_items)} task(s) from Windows Task Scheduler?", 
                                     parent=self.master)
        if confirm:
            deleted_names = []
            for iid in selected_items:
                task_name = self.scheduled_tasks_tree.item(iid, 'values')[0]
                try:
                    # Execute Windows command to remove the task
                    subprocess.run(['schtasks', '/delete', '/tn', task_name, '/f'], 
                                   check=True, capture_output=True, creationflags=subprocess.CREATE_NO_WINDOW)
                    deleted_names.append(task_name)
                except Exception as e:
                    self._log_message(f"Error deleting task {task_name}: {e}", "error")

            # Clean up internal tracking JSON
            tasks = self._load_scheduled_tasks()
            remaining_tasks = [t for t in tasks if t.get('Task Name') not in deleted_names]
            
            with open(self.scheduled_tasks_file, 'w', encoding='utf-8') as f:
                json.dump(remaining_tasks, f, indent=4, ensure_ascii=False)
            
            self._load_scheduled_tasks_to_treeview()
            messagebox.showinfo("Tasks Deleted", f"Successfully removed {len(deleted_names)} tasks.", parent=self.master)

    # --- Fixed Scheduling Logic to resolve "Incorrect Start Date" ---
    def _save_task_logic_fixed(self, dialog, task_vars):
        """
        Modified logic to ensure Windows-compatible date formatting.
        """
        # ... [validation logic for task_vars] ...
        
        # FIX: Explicitly format date to MM/DD/YYYY for schtasks compatibility
        try:
            raw_date = task_vars['start_date_picker'].get() # YYYY-MM-DD from widget
            dt_obj = datetime.strptime(raw_date, '%Y-%m-%d')
            schtasks_date = dt_obj.strftime('%m/%d/%Y') 
            
            # Construct command with the formatted date
            schtasks_command = [
                'schtasks', '/create', '/tn', task_vars['new_task_name'], 
                '/tr', task_vars['command'], '/sc', task_vars['frequency'].lower(), 
                '/st', task_vars['start_time'], '/sd', schtasks_date, '/f'
            ]
            
            # Execute command
            subprocess.run(schtasks_command, check=True, creationflags=subprocess.CREATE_NO_WINDOW, capture_output=True)
            return True
        except Exception as e:
            messagebox.showerror("Schedule Error", f"Incorrect parameters or system error: {e}", parent=dialog)
            return False

        # Tooltip for scheduler treeview
        self.scheduled_tasks_tree.bind("<Enter>", self._on_scheduler_tree_enter)
        self.scheduled_tasks_tree.bind("<Leave>", self._on_scheduler_tree_leave)
        self.scheduled_tasks_tree.bind("<Motion>", self._on_scheduler_tree_motion)
        self.tooltip_window = None

    def _on_scheduler_tree_enter(self, event):
        self.tooltip_window = tk.Toplevel(self.master)
        self.tooltip_window.wm_overrideredirect(True) # Remove window decorations
        self.tooltip_window.wm_geometry("+0+0") # Initial position, will be updated
        self.tooltip_label = ttk.Label(self.tooltip_window, text="", background="#FFFFCC", relief="solid", borderwidth=1, font=('Segoe UI', 9))
        self.tooltip_label.pack(padx=5, pady=3)

    def _on_scheduler_tree_leave(self, event):
        if self.tooltip_window:
            self.tooltip_window.destroy()
            self.tooltip_window = None

    def _on_scheduler_tree_motion(self, event):
        if self.tooltip_window:
            item = self.scheduled_tasks_tree.identify_row(event.y)
            if item:
                task_name = self.scheduled_tasks_tree.item(item, 'values')[0]
                task_info = next((t for t in self._load_scheduled_tasks() if t.get('Task Name') == task_name), None)
                if task_info:
                    tooltip_text = f"Task: {task_info.get('Task Name', 'N/A')}\n" \
                                   f"Job: {task_info.get('Job Name', 'N/A')}\n" \
                                   f"Frequency: {task_info.get('Frequency', 'N/A')}\n" \
                                   f"Start Date: {task_info.get('Start Date', 'N/A')}\n" \
                                   f"Start Time: {task_info.get('Start Time', 'N/A')}\n" \
                                   f"Next Run: {self.scheduled_tasks_tree.item(item, 'values')[3]}" # Get current next run from treeview
                    self.tooltip_label.config(text=tooltip_text)
                    # Position tooltip relative to mouse cursor
                    x = self.master.winfo_x() + event.x + 20
                    y = self.master.winfo_y() + event.y + 20
                    self.tooltip_window.wm_geometry(f"+{x}+{y}")
                else:
                    self.tooltip_window.destroy()
                    self.tooltip_window = None
            else:
                self.tooltip_window.destroy()
                self.tooltip_window = None

    def _on_tab_change_refresh_scheduler_combobox(self, event):
        selected_job_names = sorted([job['Job Name'] for job in self.job_manager.get_all_jobs()])
        self.scheduler_job_combobox['values'] = selected_job_names
        if self.scheduler_job_combobox.get() not in selected_job_names:
            self.scheduler_job_combobox.set("")

    def _open_scheduler_dialog_for_selected(self):
        selected_job_name = self.scheduler_job_combobox.get()
        if not selected_job_name:
            messagebox.showwarning("No Job Selected", "Please select a job from the dropdown to schedule.", parent=self.scheduler_frame)
            return

        job_id = None
        for job in self.job_manager.get_all_jobs():
            if job['Job Name'] == selected_job_name:
                job_id = job['id']
                break

        if job_id:
            # When creating a new schedule from the dropdown, we are not editing an existing task.
            self._schedule_job_dialog(job_id=job_id, task_name=None)
        else:
            messagebox.showerror("Error", "Selected job not found.", parent=self.scheduler_frame)

    # --- Excel Tools Tab Content ---
    def _create_excel_tools_tab(self):
        copy_sheet_labelframe = ttk.LabelFrame(self.excel_tools_frame, text="Copy Excel Sheet", padding="10", style='TLabelframe')
        copy_sheet_labelframe.pack(fill=tk.X, pady=10, padx=5)

        ttk.Label(copy_sheet_labelframe, text="Workbook Path:", style='TLabel').grid(row=0, column=0, sticky=tk.W, pady=5, padx=5)
        self.copy_workbook_path_entry = ttk.Entry(copy_sheet_labelframe, width=60)
        self.copy_workbook_path_entry.grid(row=0, column=1, pady=5, padx=5)
        ttk.Button(copy_sheet_labelframe, text="Browse...", command=lambda: self._browse_file(self.copy_workbook_path_entry, [("Excel files", "*.xlsx")]), style='ActionButton.TButton').grid(row=0, column=2, padx=5)

        ttk.Label(copy_sheet_labelframe, text="New Sheet Name:", style='TLabel').grid(row=1, column=0, sticky=tk.W, pady=5, padx=5)
        self.new_sheet_name_entry = ttk.Entry(copy_sheet_labelframe, width=50)
        self.new_sheet_name_entry.grid(row=1, column=1, pady=5, padx=5)

        ttk.Button(copy_sheet_labelframe, text="Copy Sheet", command=lambda: self._copy_excel_sheet_action(
            self.copy_workbook_path_entry.get(),
            self.new_sheet_name_entry.get(),
            self.excel_tools_frame
        ), style='ActionButton.TButton').grid(row=2, column=1, pady=10)

        bulk_update_labelframe = ttk.LabelFrame(self.excel_tools_frame, text="Bulk Update Job Excel Paths", padding="10", style='TLabelframe')
        bulk_update_labelframe.pack(fill=tk.BOTH, expand=True, pady=10, padx=5)
        
        # *** MODIFIED: UI for bulk updating only the folder path ***
        ttk.Label(bulk_update_labelframe, text="New Folder Path for Excel Files:", style='TLabel').grid(row=0, column=0, sticky=tk.W, pady=5, padx=5)
        self.new_excel_path_entry = ttk.Entry(bulk_update_labelframe, width=60)
        self.new_excel_path_entry.grid(row=0, column=1, pady=5, padx=5)
        ttk.Button(bulk_update_labelframe, text="Browse...", command=lambda: self._browse_directory(self.new_excel_path_entry), style='ActionButton.TButton').grid(row=0, column=2, padx=5)

        self.apply_to_all_var = tk.BooleanVar(value=True)
        self.apply_to_all_checkbox = ttk.Checkbutton(bulk_update_labelframe, text="Apply to ALL Jobs", variable=self.apply_to_all_var, command=lambda: self._toggle_bulk_job_selection_list(), style='TCheckbutton')
        self.apply_to_all_checkbox.grid(row=2, column=0, columnspan=2, sticky=tk.W, pady=10)

        ttk.Label(bulk_update_labelframe, text="Select Jobs (if not 'All'):", style='TLabel').grid(row=3, column=0, sticky=tk.W, pady=5, padx=5)
        self.bulk_job_list_tree = ttk.Treeview(bulk_update_labelframe, columns=("Job Name",), show="headings", selectmode="extended", height=6)
        self.bulk_job_list_tree.heading("Job Name", text="Job Name")
        self.bulk_job_list_tree.grid(row=4, column=0, columnspan=3, sticky=(tk.W, tk.E, tk.N, tk.S), padx=5, pady=5)
        
        self._populate_bulk_job_list_tree()
        self._toggle_bulk_job_selection_list()

        ttk.Button(bulk_update_labelframe, text="Apply Update", command=lambda: self._bulk_update_excel_paths_action(
            self.new_excel_path_entry.get(),
            self.apply_to_all_var.get(),
            self.excel_tools_frame
        ), style='ActionButton.TButton').grid(row=5, column=1, pady=10)

    def _populate_bulk_job_list_tree(self):
        for item in self.bulk_job_list_tree.get_children():
            self.bulk_job_list_tree.delete(item)
        for job in self.job_manager.get_all_jobs():
            self.bulk_job_list_tree.insert("", tk.END, iid=job['id'], values=(job['Job Name'],))

    def _toggle_bulk_job_selection_list(self):
        if self.apply_to_all_var.get():
            self.bulk_job_list_tree.state(['disabled'])
        else:
            self.bulk_job_list_tree.state(['!disabled'])

    def _bulk_update_excel_paths_action(self, new_directory, apply_to_all, parent_widget):
        if not new_directory or not os.path.isdir(new_directory):
            messagebox.showwarning("Input Missing", "Please provide a valid New Folder Path to update.", parent=parent_widget)
            return

        job_ids_to_update = []
        if apply_to_all:
            job_ids_to_update = [job['id'] for job in self.job_manager.get_all_jobs()]
        else:
            selected_items = self.bulk_job_list_tree.selection()
            if not selected_items:
                messagebox.showwarning("No Jobs Selected", "Please select jobs to update or check 'Apply to ALL Jobs'.", parent=parent_widget)
                return
            job_ids_to_update = [int(item) for item in selected_items]

        if not job_ids_to_update:
            messagebox.showinfo("No Jobs to Update", "No jobs were selected for update.", parent=parent_widget)
            return

        updated_count = 0
        for job_id in job_ids_to_update:
            job = self.job_manager.get_job(job_id)
            if job:
                original_full_path = job.get('Excel File Path', '')
                if not original_full_path:
                    continue # Skip jobs with no original path

                original_filename = os.path.basename(original_full_path)
                new_full_path = os.path.join(new_directory, original_filename)
                
                if new_full_path != original_full_path:
                    self.job_manager.update_job(job_id, {'Excel File Path': new_full_path})
                    updated_count += 1
        
        self.job_manager.save_jobs()
        self._refresh_all_job_views()
        messagebox.showinfo("Bulk Update Complete", f"Successfully updated Excel paths for {updated_count} jobs.", parent=parent_widget)


    def _on_job_double_click(self, event):
        item_id = event.widget.focus()
        if item_id:
            try:
                job_id = int(event.widget.item(item_id, "iid"))
                self._open_create_job_dialog(job_id)
            except ValueError:
                pass

    def _create_job_context_menu(self, tree_widget):
        menu = tk.Menu(tree_widget, tearoff=0)
        menu.add_command(label="Run Job", command=lambda: self._run_single_job_from_context(tree_widget))
        menu.add_command(label="Stop Job", command=lambda: self._stop_single_job_from_context(tree_widget))
        menu.add_separator()
        menu.add_command(label="Edit Job", command=lambda: self._edit_single_job_from_context(tree_widget))
        menu.add_command(label="Clone Job", command=lambda: self._clone_single_job_from_context(tree_widget))
        menu.add_command(label="Delete Job", command=lambda: self._delete_single_job_from_context(tree_widget))
        menu.add_separator()
        menu.add_command(label="Schedule Job", command=lambda: self._schedule_selected_job_from_context(tree_widget))
        
        tree_widget.bind("<Button-3>", lambda event: self._show_context_menu(event, tree_widget, menu))

    def _create_scheduled_task_context_menu(self, tree_widget):
        menu = tk.Menu(tree_widget, tearoff=0)
        menu.add_command(label="Run Job Now", command=lambda: self._run_scheduled_task_from_context(tree_widget))
        menu.add_separator()
        menu.add_command(label="Edit Scheduled Task", command=lambda: self._edit_scheduled_task_from_context(tree_widget))
        menu.add_command(label="Delete Scheduled Task", command=lambda: self._delete_scheduled_task_from_context(tree_widget))
        tree_widget.bind("<Button-3>", lambda event: self._show_context_menu(event, tree_widget, menu))

    def _show_context_menu(self, event, tree_widget, menu):
        # Select row under cursor
        iid = tree_widget.identify_row(event.y)
        if iid:
            # Check if the row is already selected, if not, select it
            if iid not in tree_widget.selection():
                tree_widget.selection_set(iid)
            try:
                menu.tk_popup(event.x_root, event.y_root)
            finally:
                menu.grab_release()

    def _run_single_job_from_context(self, tree_widget):
        job_id = self._get_single_selected_job_id_from_tree(tree_widget)
        if job_id is not None:
            self._run_job_in_thread(job_id)
            messagebox.showinfo("Job Started", f"Job ID {job_id} started. Check logs for details.", parent=self.master)
        else:
            messagebox.showinfo("Selection Error", "Please select a single job to run.", parent=self.master)

    def _stop_single_job_from_context(self, tree_widget):
        job_id = self._get_single_selected_job_id_from_tree(tree_widget)
        if job_id is not None:
            if self._stop_job(job_id):
                messagebox.showinfo("Job Stopped", f"Job ID {job_id} stop requested. It will stop gracefully.", parent=self.master)
            else:
                messagebox.showinfo("Not Running", f"Job ID {job_id} is not currently running.", parent=self.master)
        else:
            messagebox.showinfo("Selection Error", "Please select a single job to stop.", parent=self.master)

    def _edit_single_job_from_context(self, tree_widget):
        job_id = self._get_single_selected_job_id_from_tree(tree_widget)
        if job_id is not None:
            self._open_create_job_dialog(job_id)
        else:
            messagebox.showinfo("Selection Error", "Please select a single job to edit.", parent=self.master)

    def _clone_single_job_from_context(self, tree_widget):
        job_id = self._get_single_selected_job_id_from_tree(tree_widget)
        if job_id is not None:
            new_job_id = self.job_manager.clone_job(job_id)
            if new_job_id:
                job_name = self.job_manager.get_job(new_job_id).get('Job Name')
                messagebox.showinfo("Job Cloned", f"Job ID {job_id} was successfully cloned as:\n'{job_name}' (ID: {new_job_id}).", parent=self.master)
                self._refresh_all_job_views()
            else:
                messagebox.showerror("Error", "Failed to clone job.", parent=self.master)
        else:
            messagebox.showinfo("Selection Error", "Please select a single job to clone.", parent=self.master)


    def _delete_single_job_from_context(self, tree_widget):
        job_id = self._get_single_selected_job_id_from_tree(tree_widget)
        if job_id is not None:
            self._delete_job(job_id)
        else:
            messagebox.showinfo("Selection Error", "Please select a single job to delete.", parent=self.master)

    def _schedule_selected_job_from_context(self, tree_widget):
        job_id = self._get_single_selected_job_id_from_tree(tree_widget)
        if job_id is not None:
            self._schedule_job_dialog(job_id=job_id)
        else:
            messagebox.showinfo("Selection Error", "Please select a single job to schedule.", parent=self.master)
            
    def _get_single_selected_job_id_from_tree(self, tree_widget):
        selected_items = tree_widget.selection()
        if len(selected_items) == 1:
            try:
                return int(selected_items[0])
            except (ValueError, IndexError):
                return None
        return None

    def _refresh_all_job_views(self):
        self._load_jobs_to_dashboard()
        self._load_jobs_to_management_tree()
        self._update_log_job_filter_combobox()
        self.dashboard_group_combobox['values'] = ["All Groups"] + self._get_unique_groups()
        self._populate_bulk_job_list_tree()
        self._load_scheduled_tasks_to_treeview()
        self._update_dashboard_kpis() # Ensure dashboard KPIs are refreshed
        self._update_visualize_kpis() # Ensure visualize KPIs are refreshed

    def _delete_job(self, job_id):
        job_name = self.job_manager.get_job(job_id).get('Job Name', f'Job ID {job_id}')
        if messagebox.askyesno("Confirm Delete", f"Are you sure you want to delete job '{job_name}'?", parent=self.master):
            # First delete associated scheduled tasks
            self._delete_all_scheduled_tasks_for_job(job_id)
            # Then delete the job itself
            self.job_manager.delete_job(job_id)
            self.job_manager.save_jobs()
            messagebox.showinfo("Job Deleted", f"Job '{job_name}' and all its scheduled tasks have been deleted.", parent=self.master)
            self._refresh_all_job_views()

    def _get_unique_groups(self):
        groups = set()
        for job in self.job_manager.get_all_jobs():
            group = job.get('Group')
            if group:
                groups.add(group)
        return sorted(list(groups))

    def _run_job_in_thread(self, job_id):
        job = self.job_manager.get_job(job_id)
        if not job:
            self._log_message(f"ERROR: Job with ID {job_id} not found.", "error")
            return

        if job_id in self.running_jobs_threads and self.running_jobs_threads[job_id]['thread'].is_alive():
            self._log_message(f"Job '{job['Job Name']}' (ID: {job_id}) is already running.", "warning")
            messagebox.showwarning("Job Running", f"Job '{job['Job Name']}' is already running.", parent=self.master)
            return

        stop_flag = threading.Event()
        job_thread = threading.Thread(target=self._execute_job, args=(job_id, stop_flag), daemon=True)
        self.running_jobs_threads[job_id] = {'thread': job_thread, 'stop_flag': stop_flag}
        job_thread.start()
        self._log_message(f"INFO: Started job '{job['Job Name']}' (ID: {job_id}) in a new thread.", "info")
        self._refresh_all_job_views()

    def _stop_job(self, job_id):
        if job_id in self.running_jobs_threads:
            self.running_jobs_threads[job_id]['stop_flag'].set()
            self._log_message(f"INFO: Stop requested for job ID {job_id}.", "info")
            return True # Let _execute_job handle cleanup
        return False

    def _execute_job(self, job_id, stop_flag):
        pythoncom.CoInitialize()
        try:
            self.master.after(0, lambda: self.job_manager.update_job(job_id, {'last_run_status': 'Running'}))
            self.master.after(0, self._refresh_all_job_views)

            job = self.job_manager.get_job(job_id)
            if not job:
                self._log_message(f"ERROR: Job with ID {job_id} not found for execution.", "error")
                self.master.after(0, lambda: self.job_manager.update_job(job_id, {'last_run_status': 'Failed'}))
                self.master.after(0, self._refresh_all_job_views)
                return

            job_name = job.get("Job Name", f"Job {job_id}")
            self._log_message(f"INFO: Executing job: '{job_name}' (ID: {job_id})", "info")
            
            final_status = 'Failed'
            excel_lock = None
            
            try:
                # *** MODIFIED: Use the single full path field ***
                full_excel_path = job.get("Excel File Path", "")
                if full_excel_path:
                    with self.excel_locks_lock:
                        if full_excel_path not in self.excel_locks:
                            self.excel_locks[full_excel_path] = threading.Lock()
                        excel_lock = self.excel_locks[full_excel_path]
                    
                    self._log_message(f"INFO: Job '{job_name}' waiting for lock on: {full_excel_path}", "info")
                    excel_lock.acquire()
                    self._log_message(f"INFO: Job '{job_name}' ACQUIRED lock on: {full_excel_path}", "info")

                self._log_message("INFO: Initializing Outlook connection...", "info")
                email_processor = EmailProcessor()
                self._log_message("INFO: Outlook connection successful.", "info")

                if stop_flag.is_set():
                    raise SystemExit("Stop requested before execution.")

                status_message = email_processor.process_job(job)
                self._log_message(f"INFO: Job '{job_name}' finished with status: {status_message}", "info")

                if "error" in status_message.lower() or "failed" in status_message.lower() or "not found" in status_message.lower():
                    final_status = 'Failed'
                else:
                    final_status = 'Success'

            except SystemExit as se:
                self._log_message(f"WARNING: Job '{job_name}' (ID: {job_id}) stopped: {se}", "warning")
                final_status = 'Stopped'
            except Exception as e:
                error_trace = traceback.format_exc()
                self._log_message(f"CRITICAL ERROR during job '{job_name}' (ID: {job_id}) execution: {e}\n{error_trace}", "critical")
                final_status = 'Failed'
            finally:
                if excel_lock and excel_lock.locked():
                    excel_lock.release()
                    self._log_message(f"INFO: Job '{job_name}' RELEASED lock on its Excel file.", "info")
                
                self.master.after(0, lambda: self.job_manager.update_job(job_id, {
                    'last_run_time': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                    'last_run_status': final_status
                }))
                if job_id in self.running_jobs_threads:
                    del self.running_jobs_threads[job_id]
                self.master.after(0, self._refresh_all_job_views)
        finally:
            pythoncom.CoUninitialize()

    def _log_message(self, message, level="info"):
        log_entry = {
            "timestamp": datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
            "level": level.upper(),
            "message": message
        }
        self.job_manager.add_log_entry(log_entry)
        log_file_path = os.path.join(DATA_FOLDER_PATH, "app_log.log")
        try:
            with open(log_file_path, "a", encoding="utf-8") as f:
                f.write(f"[{log_entry['timestamp']}] [{log_entry['level']}] {log_entry['message']}\n")
        except Exception as e:
            print(f"Failed to write log to file: {e}")
        print(f"[{log_entry['timestamp']}] [{log_entry['level']}] {log_entry['message']}")
        self.master.after(0, self._view_logs)
    
    def _clear_logs(self):
        if not messagebox.askyesno("Confirm Clear Logs", "Are you sure you want to permanently delete all logs?\nThis action cannot be undone.", parent=self.master):
            return
        
        log_file_path = os.path.join(DATA_FOLDER_PATH, "app_log.log")
        try:
            with open(log_file_path, "w", encoding="utf-8") as f:
                f.truncate(0)
            
            self.job_manager.logs.clear()

            self._view_logs()
            messagebox.showinfo("Logs Cleared", "The log file has been cleared.", parent=self.master)
            self._log_message("INFO: Logs cleared by user.", "info")

        except Exception as e:
            messagebox.showerror("Error", f"Failed to clear logs: {e}", parent=self.master)
            self._log_message(f"ERROR: Failed to clear logs: {e}", "error")

    def _view_logs(self, event=None):
        selected_job_name = self.log_job_filter_combobox.get()
        selected_date_filter = self.log_date_filter_combobox.get()
        
        log_file_path = os.path.join(DATA_FOLDER_PATH, "app_log.log")
        
        self.log_text.config(state=tk.NORMAL)
        self.log_text.delete("1.0", tk.END)
        
        try:
            with open(log_file_path, 'r', encoding='utf-8') as f:
                logs = f.readlines()
            
            filtered_logs = []
            for log_line in logs:
                log_datetime_str_match = re.match(r'\[(\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2})\]', log_line)
                log_datetime = None
                if log_datetime_str_match:
                    try:
                        log_datetime = datetime.strptime(log_datetime_str_match.group(1), '%Y-%m-%d %H:%M:%S')
                    except ValueError:
                        pass
                
                matches_date = True
                if log_datetime:
                    today = datetime.now().date()
                    if selected_date_filter == "Today":
                        if log_datetime.date() != today:
                            matches_date = False
                    elif selected_date_filter == "Previous Date":
                        if log_datetime.date() != (today - timedelta(days=1)):
                            matches_date = False
                    elif selected_date_filter == "Last 7 Days":
                        seven_days_ago = today - timedelta(days=6)
                        if not (seven_days_ago <= log_datetime.date() <= today):
                            matches_date = False
                    elif selected_date_filter == "Last 30 Days":
                        thirty_days_ago = today - timedelta(days=29)
                        if not (thirty_days_ago <= log_datetime.date() <= today):
                            matches_date = False

                matches_job = True
                if selected_job_name != "All Jobs":
                    job_id_for_filter = self.job_manager.get_job_id_by_name(selected_job_name)
                    if job_id_for_filter is not None:
                        if f"ID: {job_id_for_filter}" not in log_line and f"job: '{selected_job_name}'" not in log_line:
                            matches_job = False
                    else:
                        matches_job = True


                if matches_date and matches_job:
                    filtered_logs.append(log_line)

            for line in filtered_logs:
                self.log_text.insert(tk.END, line)
        
        except FileNotFoundError:
            self.log_text.insert(tk.END, "Log file not found: " + log_file_path + "\n")
        except Exception as e:
            self.log_text.insert(tk.END, f"Error reading log file: {e}\n")
        finally:
            self.log_text.config(state=tk.DISABLED)

    def _update_log_job_filter_combobox(self):
        job_names = ["All Jobs"] + sorted([job['Job Name'] for job in self.job_manager.get_all_jobs()])
        self.log_job_filter_combobox['values'] = job_names
        if self.log_job_filter_combobox.get() not in job_names:
            self.log_job_filter_combobox.set("All Jobs")

    # --- Data Import/Export Functions ---
    def _create_import_export_tab(self):
        import_export_frame = ttk.Frame(self.import_export_frame, padding="15", style='TFrame')
        import_export_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(import_export_frame, text="Import/Export Job Configurations", font=('Segoe UI', 12, 'bold'), style='TLabel').pack(pady=10)

        # --- MODIFIED: Import Section with CSV option ---
        import_labelframe = ttk.LabelFrame(import_export_frame, text="Import Jobs", padding="10", style='TLabelframe')
        import_labelframe.pack(fill=tk.X, pady=10)
        ttk.Label(import_labelframe, text="Select a file to import job configurations. Duplicates by name will be skipped.", style='TLabel').pack(pady=5)
        
        import_buttons_frame = ttk.Frame(import_labelframe, style='TFrame')
        import_buttons_frame.pack(pady=10)
        ttk.Button(import_buttons_frame, text="Import Jobs from JSON", command=self._import_jobs, style='ActionButton.TButton').pack(side=tk.LEFT, padx=10)
        ttk.Button(import_buttons_frame, text="Import Jobs from CSV", command=self._import_jobs_from_csv, style='ActionButton.TButton').pack(side=tk.LEFT, padx=10)


        # Export Section
        export_labelframe = ttk.LabelFrame(import_export_frame, text="Export Jobs & Logs", padding="10", style='TLabelframe')
        export_labelframe.pack(fill=tk.X, pady=10)
        ttk.Label(export_labelframe, text="Export current job configurations or logs to a file.", style='TLabel').pack(pady=5)
        
        export_jobs_frame = ttk.Frame(export_labelframe, style='TFrame')
        export_jobs_frame.pack(pady=5)
        ttk.Label(export_jobs_frame, text="Export Jobs:", style='TLabel').pack(side=tk.LEFT, padx=5)
        ttk.Button(export_jobs_frame, text="Export Jobs (CSV)", command=lambda: self._export_data("jobs", "csv"), style='ActionButton.TButton').pack(side=tk.LEFT, padx=5)
        ttk.Button(export_jobs_frame, text="Export Jobs (JSON)", command=lambda: self._export_data("jobs", "json"), style='ActionButton.TButton').pack(side=tk.LEFT, padx=5)

        export_logs_frame = ttk.Frame(export_labelframe, style='TFrame')
        export_logs_frame.pack(pady=5)
        ttk.Label(export_logs_frame, text="Export Logs:", style='TLabel').pack(side=tk.LEFT, padx=5)
        ttk.Button(export_logs_frame, text="Export Logs (CSV)", command=lambda: self._export_data("logs", "csv"), style='ActionButton.TButton').pack(side=tk.LEFT, padx=5)
        ttk.Button(export_logs_frame, text="Export Logs (JSON)", command=lambda: self._export_data("logs", "json"), style='ActionButton.TButton').pack(side=tk.LEFT, padx=5)

        export_scheduled_frame = ttk.Frame(export_labelframe, style='TFrame')
        export_scheduled_frame.pack(pady=5)
        ttk.Label(export_scheduled_frame, text="Export Scheduled Tasks:", style='TLabel').pack(side=tk.LEFT, padx=5)
        ttk.Button(export_scheduled_frame, text="Export Scheduled (CSV)", command=lambda: self._export_data("scheduled_tasks", "csv"), style='ActionButton.TButton').pack(side=tk.LEFT, padx=5)
        ttk.Button(export_scheduled_frame, text="Export Scheduled (JSON)", command=lambda: self._export_data("scheduled_tasks", "json"), style='ActionButton.TButton').pack(side=tk.LEFT, padx=5)

    def _import_jobs_from_csv(self):
        file_path = filedialog.askopenfilename(
            title="Select CSV File to Import Jobs",
            filetypes=[("CSV files", "*.csv")],
            parent=self.master
        )
        if not file_path:
            return

        try:
            with open(file_path, mode='r', encoding='utf-8-sig', newline='') as f:
                reader = csv.DictReader(f)
                imported_jobs_data = [row for row in reader]

            if not imported_jobs_data:
                messagebox.showinfo("Import Info", "The selected CSV file is empty or has no data rows.", parent=self.master)
                return
            
            imported_count = self.job_manager.import_jobs(imported_jobs_data)
            
            self.job_manager.save_jobs()
            self._refresh_all_job_views()

            messagebox.showinfo("Import Complete", f"Successfully imported {imported_count} new job(s) from CSV. Jobs with existing names were skipped.", parent=self.master)

        except FileNotFoundError:
            messagebox.showerror("Import Error", f"File not found: {file_path}", parent=self.master)
        except Exception as e:
            error_trace = traceback.format_exc()
            self._log_message(f"CSV import failed: {error_trace}", "critical")
            messagebox.showerror("Import Error", f"An error occurred during CSV import: {e}\n\nCheck logs for details.", parent=self.master)


    def _import_jobs(self):
        file_path = filedialog.askopenfilename(
            title="Select JSON File to Import Jobs",
            filetypes=[("JSON files", "*.json")],
            parent=self.master
        )
        if file_path:
            try:
                with open(file_path, 'r', encoding='utf-8') as f:
                    imported_jobs_data = json.load(f)
                
                if not isinstance(imported_jobs_data, list):
                    messagebox.showerror("Import Error", "Invalid JSON format. Expected a list of jobs.", parent=self.master)
                    return
                
                imported_count = self.job_manager.import_jobs(imported_jobs_data)
                self.job_manager.save_jobs()
                self._refresh_all_job_views()
                messagebox.showinfo("Import Complete", f"Successfully imported {imported_count} new jobs.", parent=self.master)
            except json.JSONDecodeError:
                messagebox.showerror("Import Error", "Invalid JSON file.", parent=self.master)
            except Exception as e:
                messagebox.showerror("Import Error", f"An error occurred during import: {e}", parent=self.master)

    def _export_data(self, data_type, file_format):
        if data_type == "jobs":
            data = self.job_manager.get_all_jobs()
            default_filename = "jobs_export"
        elif data_type == "logs":
            data = self.job_manager.get_all_logs()
            default_filename = "logs_export"
        elif data_type == "scheduled_tasks":
            data = self._load_scheduled_tasks()
            default_filename = "scheduled_tasks_export"
        else:
            messagebox.showerror("Export Error", "Unknown data type for export.", parent=self.master)
            return

        if not data:
            messagebox.showinfo("No Data", f"No {data_type} data to export.", parent=self.master)
            return

        file_path = filedialog.asksaveasfilename(
            defaultextension=f".{file_format}",
            filetypes=[(f"{file_format.upper()} files", f"*.{file_format}")],
            initialfile=default_filename,
            parent=self.master
        )
        
        if file_path:
            try:
                if file_format == "json":
                    with open(file_path, 'w', encoding='utf-8') as f:
                        json.dump(data, f, indent=4, ensure_ascii=False)
                elif file_format == "csv":
                    if data_type == "jobs":
                        self._export_jobs_to_csv(file_path, data)
                    elif data_type == "logs":
                        self._export_logs_to_csv(file_path, data)
                    elif data_type == "scheduled_tasks":
                        self._export_scheduled_tasks_to_csv(file_path, data)
                messagebox.showinfo("Export Complete", f"{data_type.capitalize()} exported successfully to {file_path}", parent=self.master)
            except Exception as e:
                messagebox.showerror("Export Error", f"An error occurred during export: {e}", parent=self.master)

    def _export_jobs_to_csv(self, file_path, jobs_data):
        if not jobs_data: return
        
        # *** MODIFIED: Removed 'Excel File Name' from headers ***
        headers = ["id", "Job Name", "Account Email", "Sender Address", "Subject Contains", "Body Contains", "Attachment Match", "Folder Name", 
                   "Date Selection", "Excel File Path", "Status Column Header", "Status Value Cell", 
                   "Status Value", "Group", "last_run_time", "last_run_status"]
        
        with open(file_path, 'w', newline='', encoding='utf-8') as csvfile:
            writer = csv.DictWriter(csvfile, fieldnames=headers, extrasaction='ignore')
            writer.writeheader()
            for job in jobs_data:
                row_data = job.copy()
                writer.writerow(row_data)


    def _export_logs_to_csv(self, file_path, logs_data):
        if not logs_data: return
        headers = ["timestamp", "level", "message"]
        with open(file_path, 'w', newline='', encoding='utf-8') as csvfile:
            writer = csv.DictWriter(csvfile, fieldnames=headers)
            writer.writeheader()
            writer.writerows(logs_data)

    def _export_scheduled_tasks_to_csv(self, file_path, scheduled_tasks_data):
        if not scheduled_tasks_data: return
        headers = ["Task Name", "Job Name", "Frequency", "Start Date", "Start Time", "Specific Day", "Recurrence Interval", "Next Run"]
        with open(file_path, 'w', newline='', encoding='utf-8') as csvfile:
            writer = csv.DictWriter(csvfile, fieldnames=headers)
            writer.writeheader()
            for task in scheduled_tasks_data:
                row_data = {header: task.get(header, '') for header in headers}
                writer.writerow(row_data)

    def _browse_directory(self, entry_widget):
        directory_path = filedialog.askdirectory(parent=self.master)
        if directory_path:
            entry_widget.delete(0, tk.END)
            entry_widget.insert(0, directory_path)

    def _browse_file(self, entry_widget, filetypes=None):
        file_path = filedialog.askopenfilename(parent=self.master, filetypes=filetypes)
        if file_path:
            entry_widget.delete(0, tk.END)
            entry_widget.insert(0, file_path)

    def _schedule_job_dialog(self, job_id, task_name=None):
        job = self.job_manager.get_job(job_id)
        if not job:
            messagebox.showerror("Error", "Job not found.", parent=self.master)
            return

        dialog = tk.Toplevel(self.master)
        dialog.transient(self.master)
        dialog.grab_set()
        dialog.focus_set()

        is_editing = task_name is not None
        dialog.title(f"Edit Scheduled Task: {task_name}" if is_editing else f"Schedule Job: {job['Job Name']}")

        existing_task = self._get_scheduled_task_by_name(task_name) if is_editing else {}

        dialog_frame = ttk.Frame(dialog, padding="15", style='TFrame')
        dialog_frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(dialog_frame, text=f"Scheduling options for: {job['Job Name']} (ID: {job_id})", font=('Segoe UI', 10, 'bold'), style='TLabel').pack(pady=10)

        ttk.Label(dialog_frame, text="Task Name (in Windows Task Scheduler):", style='TLabel').pack(pady=2, anchor=tk.W)
        task_name_var = tk.StringVar()
        task_name_entry = ttk.Entry(dialog_frame, textvariable=task_name_var, width=60)
        task_name_entry.pack(pady=2, fill=tk.X)

        if is_editing:
            task_name_var.set(task_name)
            task_name_entry.config(state='readonly')
        else:
            suggested_name = f"OutlookAutoJob_{job_id}_{job['Job Name'].replace(' ', '_')}_{int(time.time())}"
            task_name_var.set(suggested_name)

        ttk.Label(dialog_frame, text="Frequency:", style='TLabel').pack(pady=5, anchor=tk.W)
        frequency_options = ["Daily", "Weekly", "Monthly", "Once"]
        frequency_var = ttk.Combobox(dialog_frame, values=frequency_options, state="readonly")
        frequency_var.set(existing_task.get('Frequency', "Daily"))
        frequency_var.pack(pady=2, fill=tk.X)

        ttk.Label(dialog_frame, text="Start Date:", style='TLabel').pack(pady=5, anchor=tk.W)
        start_date_val = existing_task.get('Start Date', datetime.now().strftime('%Y-%m-%d'))
        try:
            default_date = datetime.strptime(start_date_val, '%Y-%m-%d')
        except Exception:
            default_date = datetime.now()
        start_date_picker = DateEntry(dialog_frame, date_pattern='yyyy-mm-dd', width=28)
        start_date_picker.set_date(default_date)
        start_date_picker.pack(pady=2, fill=tk.X)

        ttk.Label(dialog_frame, text="Start Time (HH:MM - 24hr format):", style='TLabel').pack(pady=5, anchor=tk.W)
        start_time_val = existing_task.get('Start Time', datetime.now().strftime('%H:%M'))
        start_time_var = tk.StringVar(value=start_time_val)
        ttk.Entry(dialog_frame, textvariable=start_time_var, width=30).pack(pady=2, fill=tk.X)

        specific_day_frame = ttk.Frame(dialog_frame, style='TFrame')
        specific_day_frame.pack(pady=5, fill=tk.X, expand=True)
        ttk.Label(specific_day_frame, text="Day of Week (MON, TUE...) / Day of Month (1-31):", style='TLabel').pack(anchor=tk.W)
        specific_day_var = tk.StringVar(value=existing_task.get('Specific Day', ''))
        specific_day_entry = ttk.Entry(specific_day_frame, textvariable=specific_day_var, width=10)
        specific_day_entry.pack(anchor=tk.W)

        recurrence_frame = ttk.Frame(dialog_frame, style='TFrame')
        recurrence_frame.pack(pady=5, fill=tk.X, expand=True)
        ttk.Label(recurrence_frame, text="Recurrence Interval (e.g., every 2 days):", style='TLabel').pack(anchor=tk.W)
        recurrence_var = tk.StringVar(value=existing_task.get('Recurrence Interval', '1'))
        recurrence_entry = ttk.Entry(recurrence_frame, textvariable=recurrence_var, width=10)
        recurrence_entry.pack(anchor=tk.W)
        
        def toggle_options(event=None):
            freq = frequency_var.get()
            if freq == "Weekly" or freq == "Monthly":
                specific_day_frame.pack(pady=5, fill=tk.X, expand=True)
                recurrence_frame.pack(pady=5, fill=tk.X, expand=True)
            elif freq == "Daily":
                specific_day_frame.pack_forget()
                recurrence_frame.pack(pady=5, fill=tk.X, expand=True)
            else: # Once
                specific_day_frame.pack_forget()
                recurrence_frame.pack_forget()

        frequency_var.bind("<<ComboboxSelected>>", toggle_options)
        toggle_options()

        def _save_task_logic():
            new_task_name = task_name_var.get().strip()
            frequency = frequency_var.get()
            start_date_str = start_date_picker.get()
            start_time_str = start_time_var.get().strip()
            specific_day = specific_day_var.get().strip()
            recurrence_interval = recurrence_var.get().strip() or "1"

            if not all([new_task_name, frequency, start_date_str, start_time_str]):
                messagebox.showerror("Input Error", "All fields are required.", parent=dialog)
                return False
            if not re.match(r"^[a-zA-Z0-9_ -]+$", new_task_name):
                 messagebox.showerror("Input Error", "Task Name contains invalid characters.", parent=dialog)
                 return False
            if self._is_task_name_taken(new_task_name) and not is_editing:
                 messagebox.showerror("Input Error", "This Task Name is already in use. Please choose another.", parent=dialog)
                 return False
            try:
                dt = datetime.strptime(start_date_str, '%Y-%m-%d')
                schtasks_start_date = dt.strftime('%d/%m/%Y')
                datetime.strptime(start_time_str, '%H:%M')
                if not recurrence_interval.isdigit() or int(recurrence_interval) < 1:
                    raise ValueError("Recurrence interval must be a positive number.")
            except ValueError as e:
                messagebox.showerror("Input Error", f"Invalid date/time/number format: {e}", parent=dialog)
                return False

            command_to_run = f'"{sys.executable}" "{os.path.join(APP_BASE_DIR, "runner_script.py")}" --run-job {job_id}'
            
            schtasks_command = ['schtasks', '/create', '/tn', new_task_name, '/tr', command_to_run, '/sc', frequency.lower(), '/f']
            if frequency == "Daily":
                schtasks_command.extend(['/mo', recurrence_interval])
            elif frequency == "Weekly":
                schtasks_command.extend(['/d', specific_day.upper(), '/mo', recurrence_interval])
            elif frequency == "Monthly":
                schtasks_command.extend(['/d', specific_day, '/mo', recurrence_interval])
            schtasks_command.extend(['/st', start_time_str, '/sd', schtasks_start_date])

            try:
                self._log_message(f"INFO: Attempting to schedule task: {' '.join(schtasks_command)}", "info")
                result = subprocess.run(schtasks_command, check=True, creationflags=subprocess.CREATE_NO_WINDOW, capture_output=True, text=True)
                messagebox.showinfo("Schedule Success", f"Task '{new_task_name}' was saved successfully!", parent=dialog)
                self._log_message(f"INFO: Successfully scheduled task '{new_task_name}'. Output: {result.stdout}", "info")
                self._save_scheduled_task_data(new_task_name, job_id, job['Job Name'], frequency, start_date_str, start_time_str, specific_day, recurrence_interval)
                self._refresh_all_job_views()
                return True
            except subprocess.CalledProcessError as e:
                error_message = f"Failed to schedule task. Error: {e.stderr or e.output or str(e)}"
                messagebox.showerror("Schedule Error", error_message, parent=dialog)
                self._log_message(f"ERROR: Schtasks error for task '{new_task_name}': {error_message}", "error")
                return False
        
        button_frame = ttk.Frame(dialog, style='TFrame')
        button_frame.pack(pady=10)
        
        def save_and_close():
            if _save_task_logic():
                dialog.destroy()
        
        def save_and_add_another():
            if _save_task_logic():
                dialog.title(f"Schedule Job: {job['Job Name']}")
                task_name_var.set(f"OutlookAutoJob_{job_id}_{job['Job Name'].replace(' ', '_')}_{int(time.time())}")
                task_name_entry.config(state='normal')

        ttk.Button(button_frame, text="Save and Close", command=save_and_close).pack(side=tk.LEFT, padx=10)
        if not is_editing: # Only show 'add another' when creating new tasks
            ttk.Button(button_frame, text="Save and Add Another", command=save_and_add_another).pack(side=tk.LEFT, padx=10)
        ttk.Button(button_frame, text="Cancel", command=dialog.destroy).pack(side=tk.LEFT, padx=10)

    def _save_scheduled_task_data(self, task_name, job_id, job_name, frequency, start_date, start_time, specific_day, recurrence_interval):
        tasks = self._load_scheduled_tasks()
        
        new_task_data = {
            'Task Name': task_name,
            'Job ID': job_id,
            'Job Name': job_name,
            'Frequency': frequency,
            'Start Date': start_date,
            'Start Time': start_time,
            'Specific Day': specific_day,
            'Recurrence Interval': recurrence_interval
        }
        
        task_found = False
        for i, task in enumerate(tasks):
            if task.get('Task Name') == task_name:
                tasks[i] = new_task_data
                task_found = True
                break
        
        if not task_found:
            tasks.append(new_task_data)

        try:
            with open(self.scheduled_tasks_file, 'w', encoding='utf-8') as f:
                json.dump(tasks, f, indent=4, ensure_ascii=False)
        except Exception as e:
            self._log_message(f"ERROR: Could not save scheduled tasks data: {e}", "error")

    def _load_scheduled_tasks(self):
        if os.path.exists(self.scheduled_tasks_file):
            try:
                with open(self.scheduled_tasks_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except json.JSONDecodeError:
                self._log_message("WARNING: scheduled_tasks.json is corrupted or empty.", "warning")
                return []
        return []

    def _get_scheduled_task_by_name(self, task_name):
        tasks = self._load_scheduled_tasks()
        return next((task for task in tasks if task.get('Task Name') == task_name), {})
        
    def _is_task_name_taken(self, task_name):
        tasks = self._load_scheduled_tasks()
        return any(task.get('Task Name') == task_name for task in tasks)

    def _load_scheduled_tasks_to_treeview(self):
        for item in self.scheduled_tasks_tree.get_children():
            self.scheduled_tasks_tree.delete(item)

        tasks_to_display = self._load_scheduled_tasks()
        
        for task in tasks_to_display:
            next_run = "N/A"
            try:
                result = subprocess.run(['schtasks', '/query', '/tn', task['Task Name'], '/fo', 'LIST', '/v'], capture_output=True, text=True, check=False, creationflags=subprocess.CREATE_NO_WINDOW)
                if result.returncode == 0:
                    for line in result.stdout.splitlines():
                        if "Next Run Time:" in line:
                            next_run = line.split(":", 1)[1].strip()
                            break
                else: # Task might have been deleted manually
                    next_run = "Not Found"
            except Exception:
                next_run = "Error Querying"
            
            values = (task.get('Task Name', ''), task.get('Job Name', ''), task.get('Frequency', ''), next_run)
            self.scheduled_tasks_tree.insert("", tk.END, iid=task.get('Task Name'), values=values)
        
        self._apply_column_visibility_settings(self.scheduled_tasks_tree, self.scheduled_tasks_column_info)

    def _run_scheduled_task_from_context(self, tree_widget):
        selected_items = tree_widget.selection()
        if len(selected_items) == 1:
            task_name = selected_items[0]
            task_info = self._get_scheduled_task_by_name(task_name)
            if task_info and 'Job ID' in task_info:
                job_id = task_info['Job ID']
                self._run_job_in_thread(job_id)
                messagebox.showinfo("Job Started", f"Job '{task_info['Job Name']}' (ID: {job_id}) has been started.", parent=self.master)
            else:
                messagebox.showerror("Error", "Could not find job associated with this task.", parent=self.master)
        else:
            messagebox.showwarning("Selection Error", "Please select a single task to run.", parent=self.master)

    def _edit_scheduled_task_from_context(self, tree_widget):
        selected_items = tree_widget.selection()
        if len(selected_items) == 1:
            task_name = selected_items[0]
            task_info = self._get_scheduled_task_by_name(task_name)
            if task_info and 'Job ID' in task_info:
                self._schedule_job_dialog(job_id=task_info['Job ID'], task_name=task_name)
            else:
                messagebox.showerror("Error", "Could not find task data to edit.", parent=self.master)
        else:
            messagebox.showwarning("Selection Error", "Please select a single task to edit.", parent=self.master)

    def _delete_scheduled_task_from_context(self, tree_widget):
        selected_items = tree_widget.selection()
        if len(selected_items) == 1:
            task_name = selected_items[0]
            self._delete_scheduled_task(task_name)
        else:
            messagebox.showwarning("Selection Error", "Please select a single task to delete.", parent=self.master)

    def _delete_scheduled_task(self, task_name):
        if not messagebox.askyesno("Confirm Delete Task", f"Are you sure you want to delete the scheduled task '{task_name}'?", parent=self.master):
            return

        try:
            subprocess.run(['schtasks', '/delete', '/tn', task_name, '/f'], check=True, creationflags=subprocess.CREATE_NO_WINDOW)
            self._log_message(f"INFO: Successfully deleted Windows Task Scheduler task: '{task_name}'.", "info")
        except subprocess.CalledProcessError:
            self._log_message(f"WARNING: Task '{task_name}' not found in Windows Task Scheduler (might be already deleted). Continuing cleanup.", "warning")
        except Exception as e:
            self._log_message(f"ERROR: Unexpected error deleting task '{task_name}': {e}", "error")

        tasks = self._load_scheduled_tasks()
        tasks_after_deletion = [task for task in tasks if task.get('Task Name') != task_name]
        
        try:
            with open(self.scheduled_tasks_file, 'w', encoding='utf-8') as f:
                json.dump(tasks_after_deletion, f, indent=4, ensure_ascii=False)
            self._log_message(f"INFO: Removed task '{task_name}' from internal tracking.", "info")
            messagebox.showinfo("Task Deleted", f"Scheduled task '{task_name}' has been deleted.", parent=self.master)
        except Exception as e:
            self._log_message(f"ERROR: Could not update scheduled tasks file after deletion: {e}", "error")
        
        self._load_scheduled_tasks_to_treeview()

    def _delete_all_scheduled_tasks_for_job(self, job_id):
        all_tasks = self._load_scheduled_tasks()
        tasks_for_job = [task for task in all_tasks if task.get('Job ID') == job_id]
        
        if not tasks_for_job:
            return

        for task in tasks_for_job:
            task_name = task.get('Task Name')
            if task_name:
                self._log_message(f"INFO: Deleting associated scheduled task '{task_name}' for Job ID {job_id}", "info")
                try:
                    subprocess.run(['schtasks', '/delete', '/tn', task_name, '/f'], check=True, creationflags=subprocess.CREATE_NO_WINDOW)
                except Exception:
                    pass
        
        remaining_tasks = [task for task in all_tasks if task.get('Job ID') != job_id]
        try:
            with open(self.scheduled_tasks_file, 'w', encoding='utf-8') as f:
                json.dump(remaining_tasks, f, indent=4, ensure_ascii=False)
        except Exception as e:
            self._log_message(f"ERROR: Could not update scheduled tasks file after deleting job's tasks: {e}", "error")

    def _copy_excel_sheet_action(self, workbook_path, new_sheet_name, parent_widget):
        if not workbook_path or not os.path.exists(workbook_path):
            messagebox.showerror("Input Error", "Please provide a valid Workbook Path.", parent=parent_widget)
            return
        if not new_sheet_name:
            messagebox.showerror("Input Error", "Please provide a New Sheet Name.", parent=parent_widget)
            return

        try:
            workbook = openpyxl.load_workbook(workbook_path)
            
            if new_sheet_name in workbook.sheetnames:
                if not messagebox.askyesno("Sheet Exists", f"Sheet '{new_sheet_name}' already exists. Do you want to overwrite it?", parent=parent_widget):
                    return
                workbook.remove(workbook[new_sheet_name])

            source_sheet = workbook.active
            copied_sheet = workbook.copy_worksheet(source_sheet)
            copied_sheet.title = new_sheet_name
            
            workbook.save(workbook_path)
            messagebox.showinfo("Success", f"Sheet copied successfully to '{new_sheet_name}' in {workbook_path}", parent=parent_widget)
            self._log_message(f"INFO: Copied excel sheet from '{source_sheet.title}' to '{new_sheet_name}' in '{workbook_path}'.", "info")
        except Exception as e:
            messagebox.showerror("Error", f"Failed to copy sheet: {e}", parent=parent_widget)
            self._log_message(f"ERROR: Failed to copy excel sheet: {e}", "error")

    def _create_visualize_tab(self):
        self.visualize_kpi_frame = ttk.Frame(self.visualize_frame, padding="10", style='TFrame')
        self.visualize_kpi_frame.pack(fill=tk.X, pady=(0, 15))

        self.visualize_kpi_labels = {}

        visualize_kpi_defs = [
            ("Total Scheduled", "total_scheduled"),
            ("Runs Today", "runs_today"),
            ("Successful Runs", "successful_runs"),
            ("Failed Runs", "failed_runs")
        ]

        for i, (title, key) in enumerate(visualize_kpi_defs):
            card = ttk.Frame(self.visualize_kpi_frame, style='Card.TFrame', padding="15")
            card.grid(row=0, column=i, padx=10, pady=5, sticky="nsew")
            self.visualize_kpi_frame.grid_columnconfigure(i, weight=1)

            ttk.Label(card, text=title, style='Card.TLabel', font=('Segoe UI', 11, 'bold')).pack(anchor='w')
            value_label = ttk.Label(card, text="0", style='CardValue.TLabel')
            value_label.pack(anchor='w', pady=(5,0))
            self.visualize_kpi_labels[key] = value_label

            card.bind("<Enter>", lambda e, c=card: c.config(relief='raised', borderwidth=1))
            card.bind("<Leave>", lambda e, c=card: c.config(relief='flat', borderwidth=1))

        filter_frame = ttk.Frame(self.visualize_frame, padding="10", style='TFrame')
        filter_frame.pack(fill=tk.X, pady=(10, 5))

        ttk.Label(filter_frame, text="Select Date Range:", style='TLabel').pack(side=tk.LEFT, padx=(0, 5))
        self.visualize_date_filter_combobox = ttk.Combobox(filter_frame, values=["Today", "Last 7 Days", "Last 30 Days", "All Time"], state="readonly")
        self.visualize_date_filter_combobox.set("Today")
        self.visualize_date_filter_combobox.pack(side=tk.LEFT, padx=5)
        self.visualize_date_filter_combobox.bind("<<ComboboxSelected>>", self._update_visualize_kpis)

        ttk.Button(filter_frame, text="Refresh Data", command=self._update_visualize_kpis, style='ActionButton.TButton').pack(side=tk.LEFT, padx=15)

        ttk.Label(self.visualize_frame, text="Job Run Statistics (Filtered by Date):", font=('Segoe UI', 10, 'bold'), style='TLabel').pack(pady=(15, 5), anchor='w')

        self.visualize_chart_frame = ttk.Frame(self.visualize_frame, padding="10", style='Card.TFrame')
        self.visualize_chart_frame.pack(fill=tk.BOTH, expand=True, pady=10)
        ttk.Label(self.visualize_chart_frame, text="Detailed Charts and Graphs will appear here.", style='TLabel', foreground=_LIGHT_TEXT_COLOR).pack(pady=50)

    def _update_visualize_kpis(self, event=None):
        selected_date_range = self.visualize_date_filter_combobox.get()
        
        logs = self.job_manager.get_all_logs()
        
        filtered_logs = []
        today = datetime.now().date()
        
        for log_entry in logs:
            log_datetime_str = log_entry.get('timestamp')
            log_datetime = None
            if log_datetime_str:
                try:
                    log_datetime = datetime.strptime(log_datetime_str, '%Y-%m-%d %H:%M:%S')
                except ValueError:
                    pass

            if log_datetime:
                matches_date = False
                if selected_date_range == "Today":
                    if log_datetime.date() == today:
                        matches_date = True
                elif selected_date_range == "Last 7 Days":
                    seven_days_ago = today - timedelta(days=6)
                    if seven_days_ago <= log_datetime.date() <= today:
                        matches_date = True
                elif selected_date_range == "Last 30 Days":
                    thirty_days_ago = today - timedelta(days=29)
                    if thirty_days_ago <= log_datetime.date() <= today:
                        matches_date = True
                elif selected_date_range == "All Time":
                    matches_date = True
                
                if matches_date:
                    filtered_logs.append(log_entry)

        total_scheduled = len(self._load_scheduled_tasks())
        
        runs_today = sum(1 for log in filtered_logs if log.get('message', '').startswith('INFO: Executing job:') and datetime.strptime(log.get('timestamp'), '%Y-%m-%d %H:%M:%S').date() == today)
        successful_runs = sum(1 for log in filtered_logs if 'Success:' in log.get('message', ''))
        failed_runs = sum(1 for log in filtered_logs if log.get('level') == 'FAILED' or 'Failed' in log.get('message', ''))

        self.visualize_kpi_labels["total_scheduled"].config(text=str(total_scheduled))
        self.visualize_kpi_labels["runs_today"].config(text=str(runs_today))
        self.visualize_kpi_labels["successful_runs"].config(text=str(successful_runs))
        self.visualize_kpi_labels["failed_runs"].config(text=str(failed_runs))

        if self.visualize_frame.winfo_ismapped():
            self.master.after(5000, self._update_visualize_kpis)

    def _toggle_schedule_options(self, parent_frame):
        try:
            frequency = self.frequency_var.get()
            if frequency == "Weekly" or frequency == "Monthly":
                self.specific_day_frame.pack(pady=2)
                self.recurrence_entry.pack(pady=5)
            elif frequency == "Daily":
                self.specific_day_frame.pack_forget()
                self.recurrence_entry.pack(pady=5)
            else: # Once
                self.specific_day_frame.pack_forget()
                self.recurrence_entry.pack_forget()
        except AttributeError:
            pass
        except Exception as e:
            print(f"Error toggling schedule options: {e}")


# Main application entry point
if __name__ == "__main__":
    root = tk.Tk()
    app = OutlookAutomationApp(root)
    root.mainloop()