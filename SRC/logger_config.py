import logging
import os
from datetime import datetime
import sys

# --- Helper function for PyInstaller path handling ---
# This logger config file will now receive the base_data_path from main_app.py
# so it doesn't need to determine it itself, making it more robust.

def setup_logger(job_name, base_data_path):
    """
    Sets up a logger for a specific job, logging to a file within the data/logs directory.
    
    Args:
        job_name (str): The name of the job, used to create unique log file names.
        base_data_path (str): The absolute path to the 'data' directory.
    """
    log_dir = os.path.join(base_data_path, "logs")
    os.makedirs(log_dir, exist_ok=True)

    # Use a unique log file name per job per day
    log_file_name = f"{job_name}_{datetime.now().strftime('%Y%m%d')}.log"
    log_file_path = os.path.join(log_dir, log_file_name)

    # Create a unique logger instance for this job/file
    # Using a unique name prevents logger conflicts across multiple job runs
    logger_name = f"job_logger_{job_name}_{datetime.now().strftime('%Y%m%d%H%M%S')}_{os.getpid()}" # Add PID for extra uniqueness
    logger = logging.getLogger(logger_name)
    logger.setLevel(logging.INFO)

    # Prevent adding multiple handlers if logger already configured (common issue with re-using loggers)
    if not logger.handlers:
        # File handler
        file_handler = logging.FileHandler(log_file_path, encoding='utf-8')
        file_handler.setFormatter(logging.Formatter('%(asctime)s - %(levelname)s - %(message)s'))
        logger.addHandler(file_handler)

        # Optional: Console handler (useful during development/debugging)
        # console_handler = logging.StreamHandler(sys.stdout)
        # console_handler.setFormatter(logging.Formatter('%(asctime)s - %(levelname)s - %(message)s'))
        # logger.addHandler(console_handler)
        
    return logger