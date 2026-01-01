import win32com.client
import pythoncom

def list_all_folders():
    """Connects to Outlook and provides a structured list of all accounts and their folders."""
    pythoncom.CoInitialize()
    try:
        outlook = win32com.client.Dispatch("Outlook.Application").GetNamespace("MAPI")
        
        print("="*60)
        print("          Outlook Folder and Account Structure          ")
        print("="*60)
        print("\nThis script will help you find the correct 'Folder Name' and 'Account Email' for your jobs.\n")

        if not outlook.Folders:
            print("No accounts found in this Outlook profile.")
            return

        for account in outlook.Folders:
            print(f"\n--- Account (Mailbox): {account.Name} ---")
            print("  (Use this name for the 'Outlook Account Email' field if it's not your default account)\n")
            
            print("  Top-Level Folders:")
            try:
                if not account.Folders:
                    print("    - No top-level folders found for this account.")
                else:
                    for folder in account.Folders:
                        print(f"    - {folder.Name}")
                
                # Specifically check for Inbox and its subfolders
                try:
                    inbox = account.Folders["Inbox"]
                    if inbox.Folders:
                        print("\n    Subfolders within 'Inbox':")
                        for subfolder in inbox.Folders:
                            print(f"      - {subfolder.Name}")
                    else:
                        print("\n    (No subfolders found in 'Inbox')")
                except Exception:
                    print(f"\n    (Could not find an 'Inbox' folder in this account)")

            except Exception as e:
                print(f"    Could not read folders for this account. It might be a shared mailbox or archive. Error: {e}")

        print("\n" + "="*60)
        print("How to use this information:")
        print("1. Identify the Account (Mailbox) your target folder is in.")
        print("   - If it's NOT your primary/default account, copy the Account name (e.g., 'shared.mailbox@company.com')")
        print("     and paste it into the 'Outlook Account Email' field in your job settings.")
        print("2. Find the path to your folder. The names are CASE-SENSITIVE.")
        print("   - For a subfolder of Inbox (e.g., 'Local Monitoring'), the path is: Inbox/Local Monitoring")
        print("   - For a folder at the same level as Inbox (e.g., 'My Custom Reports'), the path is just: My Custom Reports")
        print("="*60)

    except Exception as e:
        print(f"\nAn error occurred: {e}")
        print("Please ensure Outlook is running and you have permission to access it.")
    finally:
        pythoncom.CoUninitialize()

if __name__ == "__main__":
    list_all_folders()
