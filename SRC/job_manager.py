import json
import os
import sys
from datetime import datetime

class JobManager:
    def __init__(self, data_file="jobs.json"):
        self.data_file = data_file
        self.jobs = self._load_jobs()
        self.next_id = max([job.get('id', 0) for job in self.jobs]) + 1 if self.jobs else 1
        self.logs = []

    def _load_jobs(self):
        os.makedirs(os.path.dirname(self.data_file), exist_ok=True)
        if not os.path.exists(self.data_file):
            return []
        try:
            with open(self.data_file, 'r', encoding='utf-8') as f:
                return json.load(f)
        except (json.JSONDecodeError, FileNotFoundError):
            return []
        except Exception as e:
            print(f"Error loading jobs: {e}")
            return []

    def save_jobs(self):
        os.makedirs(os.path.dirname(self.data_file), exist_ok=True)
        with open(self.data_file, 'w', encoding='utf-8') as f:
            json.dump(self.jobs, f, indent=4)

    def get_all_jobs(self):
        return list(self.jobs)

    def get_job(self, job_id):
        return next((job for job in self.jobs if job.get('id') == job_id), None)

    def add_job(self, job_data):
        job_data['id'] = self.next_id
        job_data.setdefault('last_run_status', 'Ready')
        job_data.setdefault('last_run_time', 'N/A')
        self.jobs.append(job_data)
        self.next_id += 1
        self.save_jobs()
        return job_data['id']

    def update_job(self, job_id, updated_data):
        for i, job in enumerate(self.jobs):
            if job.get('id') == job_id:
                # Preserve original status/time if not in the update payload
                current_status = job.get('last_run_status', 'Ready')
                current_time = job.get('last_run_time', 'N/A')
                self.jobs[i].update(updated_data)
                self.jobs[i].setdefault('last_run_status', current_status)
                self.jobs[i].setdefault('last_run_time', current_time)
                self.save_jobs()
                return True
        return False

    def clone_job(self, job_id):
        """Clones a job, giving it a new name and ID."""
        job_to_clone = self.get_job(job_id)
        if not job_to_clone:
            return None
        
        new_job_data = job_to_clone.copy()
        
        # Create a new unique name
        original_name = new_job_data.get("Job Name", "Unnamed Job")
        clone_count = 1
        new_name = f"{original_name} (Copy)"
        existing_names = {j.get("Job Name") for j in self.jobs}
        while new_name in existing_names:
            clone_count += 1
            new_name = f"{original_name} (Copy {clone_count})"
            
        new_job_data['Job Name'] = new_name
        
        # Reset status fields for the new job
        new_job_data['last_run_status'] = 'Ready'
        new_job_data['last_run_time'] = 'N/A'
        
        # The add_job method will assign a new ID and save
        return self.add_job(new_job_data)

    def delete_job(self, job_id):
        initial_len = len(self.jobs)
        self.jobs = [job for job in self.jobs if job.get('id') != job_id]
        if len(self.jobs) < initial_len:
            self.save_jobs()
            return True
        return False
        
    def add_log_entry(self, entry):
        self.logs.append(entry)

    def get_all_logs(self):
        return self.logs

    def get_job_id_by_name(self, name):
        return next((job.get('id') for job in self.jobs if job.get('Job Name') == name), None)

    def import_jobs(self, imported_jobs_data):
        imported_count = 0
        existing_job_names = {job.get('Job Name') for job in self.jobs}
        for new_job_data in imported_jobs_data:
            job_name = new_job_data.get('Job Name')
            if job_name and job_name not in existing_job_names:
                new_job_data.pop('id', None)
                self.add_job(new_job_data)
                imported_count += 1
                existing_job_names.add(job_name)
        self.save_jobs()
        return imported_count

