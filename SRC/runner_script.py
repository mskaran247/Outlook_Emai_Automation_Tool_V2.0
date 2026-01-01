import sys
import os
import tkinter as tk
from datetime import datetime
import traceback # Import traceback for detailed error logging
import threading # Import threading for the stop_flag

# Adjust path to allow imports from src (if runner_script.py is in src/)
# This makes sure Python can find job_manager, email_processor, etc.
current_dir = os.path.dirname(os.path.abspath(__file__))
parent_dir = os.path.dirname(current_dir)
sys.path.insert(0, current_dir) # Add current dir for modules in SRC
sys.path.insert(0, parent_dir) # Add parent dir if any modules are there

# --- MODIFIED: Import from the correct main application file ---
from main_app3 import OutlookAutomationApp

if __name__ == '__main__':
    # --- MODIFIED: Use the same command line argument as the scheduler ---
    if len(sys.argv) > 2 and sys.argv[1] == '--run-job':
        job_id = None
        try:
            job_id = int(sys.argv[2])

            # Create a dummy Tkinter root as some functions (like messagebox) might depend on it
            # and to handle potential UI interactions from the main_app's _execute_job.
            root = tk.Tk()
            root.withdraw() # Hide the main window

            app_instance = OutlookAutomationApp(root) # Initialize with a dummy root

            # --- MODIFIED: Create and pass the required stop_flag event ---
            stop_flag = threading.Event()
            # Directly call the job execution logic from the app instance
            app_instance._execute_job(job_id, stop_flag)

            # Important: Give Tkinter a chance to process internal events (like messageboxes)
            # This is crucial for messageboxes triggered by the _execute_job to show up
            # before the script potentially exits due to scheduler.
            root.update_idletasks()
            root.destroy() # Clean up the dummy root

        except Exception as e:
            # --- MODIFIED: Define Application Data Path in C:\ProgramData to log errors consistently ---
            APP_NAME = "Outlook2ExcelAutomation"
            PROGRAM_DATA_ROOT = os.environ.get("ProgramData", "C:\\ProgramData")
            DATA_FOLDER_PATH = os.path.join(PROGRAM_DATA_ROOT, APP_NAME)
            
            # Ensure the directory exists. The main app should have created it, but this is a fallback.
            if not os.path.exists(DATA_FOLDER_PATH):
                os.makedirs(DATA_FOLDER_PATH, exist_ok=True)

            error_log_path = os.path.join(DATA_FOLDER_PATH, "scheduler_errors.log")

            with open(error_log_path, "a", encoding='utf-8') as f:
                job_id_str = str(job_id) if job_id is not None else "UNKNOWN"
                f.write(f"[{datetime.now()}] Error running scheduled job (ID: {job_id_str}): {e}\n")
                f.write(f"Traceback:\n{traceback.format_exc()}\n") # Log full traceback for debugging
            # If running non-interactively, printing to stderr might also capture in task scheduler logs
            print(f"Error running scheduled job (ID: {job_id_str}): {e}", file=sys.stderr)
            traceback.print_exc(file=sys.stderr)

    else:
        print("This script is intended to be run by the Windows Task Scheduler with a job ID.")
        print("Usage: python runner_script.py --run-job <JOB_ID>")