import win32com.client
import pythoncom
import os
import re
from datetime import datetime, timedelta

print("[DEBUG] Loaded email_processor.py from:", __file__)

class EmailProcessor:
    def __init__(self, app_logger=None):
        """
        app_logger: optional callable(message:str, level:str)
                    level one of: info, warning, error, critical
        """
        self._app_logger = app_logger
        try:
            self.outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        except Exception as e:
            self._log(f"Could not connect to Outlook. Please ensure Outlook is running. Error: {e}", "critical")
            raise

    # ---------- Logging helpers ----------
    def _log(self, msg, level="info"):
        # Always print to console
        print(f"[{level.upper()}] {msg}")
        # Send to app logger if provided
        if callable(self._app_logger):
            try:
                self._app_logger(msg, level)
            except Exception:
                pass

    # ---------- Outlook utilities ----------
    def _resolve_mailbox_and_folder(self, account_email, folder_path):
        """
        Step 1: If account_email is specified, strictly match that mailbox.
        If no account_email provided, return a list of folders from all configured mailboxes.
        Then navigate to the folder path relative to that mailbox root.
        """
        if account_email:
            self._log(f"Looking for mailbox: {account_email}", "info")
            target_root = None
            for store in self.outlook.Folders:
                if str(store.Name).strip().lower() == str(account_email).strip().lower():
                    target_root = store
                    break
            if not target_root:
                self._log(f"Desired mailbox not found: {account_email}", "error")
                raise ValueError("Desired mailbox not found")
            self._log(f"Mailbox found: {target_root.Name}", "info")
            
            # Navigate to specific folder in the target mailbox
            parts = [p for p in str(folder_path or "Inbox").split('/') if p]
            current = target_root
            for part in parts:
                try:
                    current = current.Folders[part]
                except Exception:
                    msg = f"Subfolder '{part}' not found under '{current.Name}'"
                    self._log(msg, "error")
                    raise FileNotFoundError(msg)
            
            self._log(f"Accessed folder: {current.Name}", "info")
            return current
        else:
            # No specific account - get folders from all configured mailboxes
            self._log("No account specified. Searching all configured mailboxes...", "info")
            all_folders = []
            parts = [p for p in str(folder_path or "Inbox").split('/') if p]
            
            for store in self.outlook.Folders:
                try:
                    current = store
                    # Navigate through folder path for each store
                    for part in parts:
                        current = current.Folders[part]
                    
                    all_folders.append(current)
                    self._log(f"Found folder '{current.Name}' in mailbox: {store.Name}", "info")
                except Exception:
                    # Folder doesn't exist in this mailbox, skip it
                    self._log(f"Folder path '{folder_path}' not found in mailbox: {store.Name}", "info")
                    continue
            
            if not all_folders:
                msg = f"Folder path '{folder_path}' not found in any configured mailbox"
                self._log(msg, "error")
                raise FileNotFoundError(msg)
            
            self._log(f"Found {len(all_folders)} matching folders across all mailboxes", "info")
            return all_folders

    def _build_date_restrict(self, date_selection):
        now = datetime.now()
        if date_selection == "Current Date":
            start = now.replace(hour=0, minute=0, second=0, microsecond=0)
            end = start + timedelta(days=1)
            return f"[ReceivedTime] >= '{start.strftime('%m/%d/%Y %I:%M %p')}' AND [ReceivedTime] < '{end.strftime('%m/%d/%Y %I:%M %p')}'"
        elif date_selection == "Previous Date":
            y = now - timedelta(days=1)
            start = y.replace(hour=0, minute=0, second=0, microsecond=0)
            end = start + timedelta(days=1)
            return f"[ReceivedTime] >= '{start.strftime('%m/%d/%Y %I:%M %p')}' AND [ReceivedTime] < '{end.strftime('%m/%d/%Y %I:%M %p')}'"
        elif date_selection == "Last 7 days":
            start = now - timedelta(days=7)
            return f"[ReceivedTime] >= '{start.strftime('%m/%d/%Y %I:%M %p')}'"
        elif date_selection == "Last 30 days":
            start = now - timedelta(days=30)
            return f"[ReceivedTime] >= '{start.strftime('%m/%d/%Y %I:%M %p')}'"
        return ""  # All Dates

    def _iter_messages(self, items):
        # Reliable iteration across COM collection
        for i in range(1, len(items) + 1):
            yield items.Item(i)

    # ---------- Content helpers ----------
    def _email_has_attachment_content(self, email_item, needle):
        temp_root = os.environ.get("TEMP", "C:\\Temp")
        try:
            for att in email_item.Attachments:
                name = (att.FileName or "").lower()
                if name.endswith((".txt", ".log", ".csv", ".xml")):
                    temp_file = os.path.join(temp_root, att.FileName)
                    try:
                        att.SaveAsFile(temp_file)
                        with open(temp_file, "r", encoding="utf-8", errors="ignore") as f:
                            if needle in f.read():
                                return True
                    except Exception:
                        pass
                    finally:
                        try:
                            if os.path.exists(temp_file):
                                os.remove(temp_file)
                        except Exception:
                            pass
        except Exception:
            return False
        return False

    def _update_excel_safe(self, excel_full_path, header, status_cell, status_text, prefer_color="red"):
        if not excel_full_path:
            self._log("Excel File Path not configured. Skipping Excel update.", "error")
            return
        if not os.path.isfile(excel_full_path):
            self._log(f"Excel file does not exist: {excel_full_path}. Skipping Excel update.", "error")
            return
        try:
            from excel_updater import ExcelUpdater
            updater = ExcelUpdater(excel_full_path, header, status_cell)
            color_map = {"red": "red", "orange": "orange", "green": "green"}
            updater.update_status(status_text, color=color_map.get(prefer_color, "red"))
        except Exception as e:
            self._log(f"Failed to update Excel: {e}", "error")

    # ---------- Main pipeline ----------
    def process_job(self, job):
        """
        Steps:
        1) Strict mailbox match (or default mailbox)
        2) Filter by date/time (Outlook Restrict)
        3) Strict sender match; optional error/warning scan halts immediately
        4) Strict subject contains (unless 'None'/blank), optional body/attachment filters
        5) Update Excel with final status
        """
        job_name = job.get("Job Name", "Untitled Job")
        account_email = (job.get("Account Email") or "").strip()
        folder_name = (job.get("Folder Name") or "Inbox").strip() or "Inbox"

        sender_address = (job.get("Sender Address") or "").strip()
        subject_contains = (job.get("Subject Contains") or "").strip()
        body_contains = (job.get("Body Contains") or "").strip()
        attachment_match = (job.get("Attachment Match") or "").strip()
        date_selection = job.get("Date Selection", "All Dates")
        check_for_errors = job.get("Check for Errors", True)

        excel_full_path = (job.get("Excel File Path") or "").strip()
        header = job.get("Status Column Header", "")
        status_cell = job.get("Status Value Cell", "")
        status_value = job.get("Status Value", "Success")

        self._log(f"Starting validation for job '{job_name}'", "info")

        # Step 1: mailbox + folder
        try:
            folder_result = self._resolve_mailbox_and_folder(account_email, folder_name)
            # Handle both single folder and list of folders
            folders = [folder_result] if not isinstance(folder_result, list) else folder_result
        except Exception as e:
            final_status = "Desired mailbox not found" if "mailbox" in str(e).lower() else str(e)
            self._update_excel_safe(excel_full_path, header, status_cell, final_status, prefer_color="red")
            return final_status

        # Step 2: date/time filter (process all folders)
        try:
            all_date_filtered = []
            restrict = self._build_date_restrict(date_selection)
            
            for folder in folders:
                items = folder.Items
                items.Sort("[ReceivedTime]", True)
                if restrict:
                    self._log(f"Applying date filter to folder '{folder.Name}': {restrict}", "info")
                    items = items.Restrict(restrict)
                folder_emails = list(self._iter_messages(items))
                all_date_filtered.extend(folder_emails)
                self._log(f"Found {len(folder_emails)} emails in folder '{folder.Name}'", "info")
            
            date_filtered = all_date_filtered
            self._log(f"Total date-filtered emails across all folders: {len(date_filtered)}", "info")
        except Exception as e:
            final_status = f"Error filtering by date: {e}"
            self._log(final_status, "error")
            self._update_excel_safe(excel_full_path, header, status_cell, "Error filtering by date", prefer_color="red")
            return final_status

        # Step 3: strict sender verification
        if sender_address:
            matched_sender = [m for m in date_filtered if (getattr(m, 'SenderEmailAddress', '') or '').lower() == sender_address.lower()]
            if not matched_sender:
                msg = f"Sender not found: {sender_address}"
                self._log(msg, "error")
                self._update_excel_safe(excel_full_path, header, status_cell, "Sender not found", prefer_color="red")
                return "Sender not found"
        else:
            matched_sender = date_filtered

        # Optional error/warning scan (halts immediately)
        # if check_for_errors:
        #     for m in matched_sender:
        #         body_text = getattr(m, 'Body', '') or ''
        #         lower = body_text.lower()
        #         if re.search(r'\b(error|errors|failed)\b', lower):
        #             self._log(f"Error detected in email body. Subject: {getattr(m,'Subject','')}", "error")
        #             self._log(f"--- EMAIL BODY START ---\n{body_text}\n--- EMAIL BODY END ---", "error")
        #             self._update_excel_safe(excel_full_path, header, status_cell, "Error in Email Body", prefer_color="red")
        #             return "Error in Email Body"
        #         if re.search(r'\bwarning\b', lower):
        #             self._log(f"Warning detected in email body. Subject: {getattr(m,'Subject','')}", "warning")
        #             self._log(f"--- EMAIL BODY START ---\n{body_text}\n--- EMAIL BODY END ---", "warning")
        #             self._update_excel_safe(excel_full_path, header, status_cell, "Warning in Email Body", prefer_color="orange")
        #             return "Warning in Email Body"

        # Step 4: strict subject contains (unless blank/'none')
        subject_filter = subject_contains.strip()
        if subject_filter and subject_filter.lower() != "none":
            matched_subject = [m for m in matched_sender if subject_filter.lower() in (getattr(m, 'Subject', '') or '').lower()]
            if not matched_subject:
                self._log(f"Email not found (subject does not contain '{subject_filter}')", "error")
                self._update_excel_safe(excel_full_path, header, status_cell, "No Email Received", prefer_color="red")
                return "Email not found"
        else:
            matched_subject = matched_sender

        # Optional body_contains (unless blank/'none')
        body_filter = body_contains.strip()
        if body_filter and body_filter.lower() != "none":
            matched_body = [m for m in matched_subject if body_filter.lower() in (getattr(m, 'Body', '') or '').lower()]
            if not matched_body:
                self._log("No email matches required body text.", "error")
                self._update_excel_safe(excel_full_path, header, status_cell, "Email not found", prefer_color="red")
                return "Email not found"
        else:
            matched_body = matched_subject

        # Optional attachment content
        if attachment_match:
            chosen = None
            for m in matched_body:
                if self._email_has_attachment_content(m, attachment_match):
                    chosen = m
                    break
            if not chosen:
                self._log("No email matches required attachment content.", "error")
                self._update_excel_safe(excel_full_path, header, status_cell, "Email not found", prefer_color="red")
                return "Email not found"
            matched_final = chosen
        else:
            matched_final = matched_body[0] if matched_body else None

        if not matched_final:
            self._log("Email not found after applying all criteria.", "error")
            self._update_excel_safe(excel_full_path, header, status_cell, "Email not found", prefer_color="red")
            return "Email not found"

        # Step 5: Update Excel with Success
        self._log(f"Email matched. Subject: {getattr(matched_final, 'Subject', '')}", "info")
        self._update_excel_safe(excel_full_path, header, status_cell, status_value, prefer_color="green")
        return f"Success: '{status_value}'"
