import os
import shutil
import pandas as pd
import openpyxl
import re
from datetime import datetime
import win32com.client as win32
import time 

# === CONFIGURATION ===
# Single master input file for all processes
MASTER_INPUT_FILE = r'C:\Script\rmg\Input_Data.xlsx'

# --- Weekly Report Config ---
WEEKLY_REPORT_OUTPUT_PATH = r'C:\Office\OneDrive - ATOS\Desktop\1_WK-Prolinks.xlsx'
WGR_INPUT_SHEET = "WGRInput"
EMAIL_SHEET_NAME = "Email"
ATTACHMENT_SHEET = "Report"
FILE_LINK_HEADER = "File Link"
DATE_CELL_TO_UPDATE = 'C3'

# --- Monthly Report (Copy, Rename, Link) Config ---
MGR_INPUT_SHEET = "MGRInput"
CRL_OUTPUT_PATH = r"C:\Office\OneDrive - ATOS\Desktop\123_Prolinks.xlsx"

# --- File Export Config ---
IGT_EXPORT_DESTINATION = "C:\\Office\\ATOS\\zzIGTTemp"
INV_EXPORT_DESTINATION = "C:\\Office\\ATOS\\zzINVTemp"

# --- Retry Configuration for Locked Files ---
MAX_RETRIES = 3
RETRY_DELAY = 2 # seconds

# === WEEKLY REPORT FUNCTIONS ===

def get_latest_file(folder_path):
    """Finds the most recently modified file in a given folder."""
    if not os.path.isdir(folder_path):
        print(f"Folder does not exist: {folder_path}")
        return None
    try:
        all_files = [os.path.join(folder_path, f)
                     for f in os.listdir(folder_path)
                     if os.path.isfile(os.path.join(folder_path, f))]
        return max(all_files, key=os.path.getmtime) if all_files else None
    except Exception as e:
        print(f"Error accessing files in {folder_path}: {e}")
        return None

def generate_new_prefix(date_input):
    """Generates a new file prefix based on the date (e.g., 'YYYY-MM-DD_Week##')."""
    dt = pd.to_datetime(date_input)
    return f"{dt.strftime('%Y-%m-%d')}_Week{dt.isocalendar()[1]}"

def clean_old_prefix(filename):
    """Removes old date-based prefixes from a filename."""
    cleaned = re.sub(r'(-)?\d{4}-\d{2}-\d{2}_Week\d{1,2}(-)?', '-', filename).strip('-')
    return re.sub(r'-+', '-', cleaned).strip('-')


def prompt_unlock_file(file_path):
    """Ask the user to close a locked file and retry, or skip."""
    while True:
        user_input = input(f"⚠️ File is currently in use or locked: {file_path}. Close it and type Y to retry, N to skip: ").strip().lower()
        if user_input in ['y', 'yes']:
            return True
        if user_input in ['n', 'no']:
            return False
        print("Please enter Y or N.")


def rename_file_cleanly(file_path, new_date_input):
    """Copies a file and renames it with a new, clean prefix, with retry logic."""
    folder = os.path.dirname(file_path)
    filename = os.path.basename(file_path)
    name_part, ext = os.path.splitext(filename)
    new_prefix = generate_new_prefix(new_date_input)
    cleaned_name = clean_old_prefix(name_part)
    new_filename = f"{new_prefix}-{cleaned_name}{ext}"
    new_file_path = os.path.join(folder, new_filename)

    # --- CRITICAL DEBUGGING PRINT STATEMENTS ---
    print(f"*** DEBUG SOURCE PATH: {file_path}") 
    print(f"*** DEBUG DESTINATION PATH: {new_file_path}") 
    # --- END DEBUGGING PRINT STATEMENT ---
    
    # --- Start Retry Logic for WinError 32 ---
    for attempt in range(MAX_RETRIES):
        try:
            print(f"DEBUG: Attempt {attempt + 1}/{MAX_RETRIES}. Starting copy operation...")
            shutil.copy2(file_path, new_file_path)
            print(f"Copied: {filename} → {new_filename}")
            return new_file_path, filename, new_filename
        except PermissionError as e:
            print(f"⚠️ Permission Error (WinError 32) on attempt {attempt + 1}: {e}")
            if prompt_unlock_file(file_path):
                time.sleep(RETRY_DELAY)
                continue
            raise PermissionError(f"User skipped retrying locked file '{filename}'.") from e
        except Exception as e:
            # Re-raise other unexpected errors
            raise Exception(f"An unexpected error occurred during copy/rename: {e}") from e
            
    # If this point is reached, the input file is still not accessible after retries
    raise PermissionError(f"Failed to copy file '{filename}' after {MAX_RETRIES} attempts. Access is denied or file remains locked.")
    # --- End Retry Logic ---

def safe_read_excel(input_path, sheet_name=None):
    """Read an Excel sheet safely, prompting user when the file is locked."""
    for attempt in range(MAX_RETRIES):
        try:
            return pd.read_excel(input_path, sheet_name=sheet_name)
        except PermissionError as e:
            print(f"⚠️ Permission Error reading Excel {input_path}: {e}")
            if prompt_unlock_file(input_path):
                time.sleep(RETRY_DELAY)
                continue
            raise
        except Exception:
            raise
    raise PermissionError(f"Failed to read Excel file '{input_path}' after {MAX_RETRIES} attempts.")


def process_weekly_reports(input_path, input_sheet, output_path, date_cell='A1'):
    """Processes the main weekly report generation from a specific worksheet."""
    try:
        df = safe_read_excel(input_path, sheet_name=input_sheet)
    except Exception as e:
        print(f"Error reading Excel input: {e}")
        return
        
    report_wb = openpyxl.Workbook()
    sheet = report_wb.active
    sheet.title = "Report"
    sheet.append(["File Link", "Source Folder", "Original Filename", "Renamed Filename"])
    
    for idx, row in df.iterrows():
        source_folder = row.get('Source')
        date_str = row.get('Date')
        
        if not (source_folder and pd.notna(date_str)):
            print(f"Skipping row {idx + 2}: Missing Source or Date.")
            continue
            
        latest_file = get_latest_file(source_folder)
        if not latest_file:
            print(f"Skipping row {idx + 2}: No file found in source folder.")
            continue
            
        try:
            date = pd.to_datetime(date_str)
        except Exception as e:
            print(f"Invalid date at row {idx + 2}: {e}")
            continue
            
        new_file_path, orig_name, new_name = None, None, None
        
        # --- NEW: Robust Error Handling for Copy/Rename Failure ---
        try:
            # If rename_file_cleanly fails after all retries, it raises PermissionError
            new_file_path, orig_name, new_name = rename_file_cleanly(latest_file, date)
        except PermissionError as pe:
            print(f"❌ FAILED TO PROCESS REPORT: The file '{os.path.basename(latest_file)}' is permanently LOCKED or access is denied.")
            print(f"   Details: {pe}")
            continue # Skip to the next report if the file is permanently locked
        except Exception as e:
            print(f"❌ An unexpected error occurred while processing: {e}")
            continue
            
        # --- Continue with File Update (Date stamping the copied file) ---
        try:
            wb = openpyxl.load_workbook(new_file_path)
            ws = wb.active
            ws[date_cell] = date.strftime('%Y-%m-%d')
            wb.save(new_file_path)
        except Exception as e:
            print(f"Failed to update date in {new_name}: {e}")
            
        # --- Update Report Sheet ---
        row_num = sheet.max_row + 1
        cell_link = sheet.cell(row=row_num, column=1, value=new_file_path)
        cell_link.hyperlink = new_file_path
        cell_link.style = "Hyperlink"
        sheet.cell(row=row_num, column=2, value=source_folder)
        sheet.cell(row=row_num, column=3, value=orig_name)
        sheet.cell(row=row_num, column=4, value=new_name)
        
    try:
        report_wb.save(output_path)
        print(f"Report saved: {output_path}")
    except Exception as e:
        print(f"Error saving report: {e}")

def send_emails(input_file, email_sheet_name, report_file):
    """Sends emails with the generated reports as attachments."""
    try:
        # Read the entire sheet into a DataFrame
        # Setting 'header=None' and adding dtype=str ensures all columns are read
        # as strings, preventing pandas from injecting NaN for empty cells.
        email_df = pd.read_excel(input_file, sheet_name=email_sheet_name, header=0, keep_default_na=False)
    except Exception as e:
        print(f"Error loading email data from {input_file} [{email_sheet_name}]: {e}")
        return
        
    try:
        report_wb = openpyxl.load_workbook(report_file, data_only=True)
        report_sheet = report_wb[ATTACHMENT_SHEET]
    except Exception as e:
        print(f"Error loading report file: {e}")
        return

    file_links = []
    file_link_col = None
    
    try:
        header_row = next(report_sheet.iter_rows(min_row=1, max_row=1, values_only=True))
        for idx, val in enumerate(header_row):
            if val and str(val).strip().lower() == FILE_LINK_HEADER.lower():
                file_link_col = idx
                break
    except StopIteration:
        print("Report sheet is empty.")
        report_wb.close()
        return

    if file_link_col is None:
        print("No 'File Link' column found in the report.")
        report_wb.close()
        return

    for row in report_sheet.iter_rows(min_row=2, values_only=True):
        if row and len(row) > file_link_col:
            path = row[file_link_col]
            if path:
                file_links.append(os.path.normpath(str(path).strip()))

    try:
        outlook, outlook_started_by_script = get_outlook_application()
    except Exception as e:
        print(f"Outlook error: {e}")
        report_wb.close()
        return

    for index, row in email_df.iterrows():
        # --- NEW ROBUST READING LOGIC ---
        
        # Access column A (index 0) for Ref, Column B (index 1) for To Email
        # .get() is safer than iloc here as it returns None for missing columns
        
        # NOTE: If your Excel sheet has blank rows *above* the data, the row indices will be off.
        # We assume the first non-header row in the DF is the first row of data.
        
        # Using row.get(column_name) and relying on the original header names is often best 
        # unless we know the column names are truly inconsistent.
        # Let's revert to header name access, but ensure empty strings are returned for missing data.
        
        ref = str(row.get('Ref', '')).strip() or str(row.iloc[0] or '').strip() if len(row) > 0 else ''
        to_email = str(row.get('To', '')).strip() or str(row.iloc[1] or '').strip() if len(row) > 1 else ''
        cc_email = str(row.get('CC', '')).strip() or str(row.iloc[2] or '').strip() if len(row) > 2 else ''
        
        # Final check for emptiness
        if not ref or not to_email:
             # index + 2 accounts for 0-based index and 1 header row
             print(f"Skipping email row {index + 2}: Missing Ref or To Email (Ref='{ref}', To='{to_email}').")
             continue
    
        matched_paths = [link for link in file_links if ref.lower() in os.path.basename(link).lower()]
        if not matched_paths:
            print(f"No matching report file(s) found for reference '{ref}'.")
            continue

        for match_path in matched_paths:
            if not os.path.isfile(match_path):
                print(f"Report file does not exist on disk: {match_path}")
                continue

            try:
                mail = outlook.CreateItem(0)
                mail.To = to_email
                mail.CC = cc_email
                mail.Subject = f"Weekly Report: {os.path.basename(match_path)}"
                
                # Use .Display() to ensure the signature is loaded
                mail.Display()
                signature = mail.HTMLBody
                
                mail.Attachments.Add(match_path)
                
                message = f"<p>Dear Team,</p><p>Attached is your Weekly Report: <b>{os.path.basename(match_path)}</b>.</p><br>"
                mail.HTMLBody = message + signature

                # In production you can enable sending. Set to True to send for real.
                send_now = True
                if send_now:
                    mail.Send()
                    print(f"✅ Email SENT to {to_email} for reference '{ref}' and file '{match_path}'")
                else:
                    mail.Display()
                    print(f"ℹ️ Email prepared (not sent) to {to_email} for reference '{ref}' and file '{match_path}'")
            except Exception as e:
                print(f"❌ Failed to create or send email to {to_email} ({match_path}): {e}")

    if outlook_started_by_script:
        try:
            print("Closing Outlook started by script.")
            outlook.Quit()
        except Exception as e:
            print(f"Failed to close Outlook: {e}")
    else:
        print("Outlook was already running; leaving it open.")
    
    # Close the report workbook object
    report_wb.close()


def get_outlook_application():
    """Returns an Outlook application object and a flag indicating whether it was started by this script."""
    try:
        outlook = win32.GetActiveObject("Outlook.Application")
        print("Outlook already running: using existing instance.")
        return outlook, False
    except Exception:
        print("Outlook not running: starting a new instance.")
        outlook = win32.Dispatch("Outlook.Application")
        # Give Outlook a moment to fully spin up for COM operations
        time.sleep(2)
        return outlook, True


def process_copy_rename_link(input_file, input_sheet, output_file_path):
    """Copies folders, renames files, and creates an Excel report with hyperlinks."""
    try:
        df = safe_read_excel(input_file, sheet_name=input_sheet)
    except Exception as e:
        print(f"Error reading Excel input {input_file} [{input_sheet}]: {e}")
        return
        
    row_index = 0

    workbook = openpyxl.Workbook()
    if "Sheet" in workbook.sheetnames:
        workbook.remove(workbook["Sheet"])

    while row_index < len(df):
        row = df.iloc[row_index]

        if 'Source' in df.columns and 'Destination' in df.columns and 'OldWord' in df.columns and 'NewWord' in df.columns:
            source_folder = row['Source']
            dest_folder = row['Destination']
            old_word = str(row['OldWord'])
            new_word = str(row['NewWord'])

            if not os.path.exists(dest_folder):
                try:
                    # Added retry for shutil.copytree as well, since it involves multiple file ops
                    for attempt in range(MAX_RETRIES):
                        try:
                            shutil.copytree(source_folder, dest_folder)
                            print(f"Created destination folder: {dest_folder}")
                            break # Success, break out of retry loop
                        except PermissionError as e:
                            print(f"⚠️ CopyTree Permission Error on attempt {attempt + 1}: {e}")
                            if prompt_unlock_file(source_folder):
                                time.sleep(RETRY_DELAY)
                                continue
                            print(f"Skipped folder due to locked source: {source_folder}")
                            row_index += 1
                            break
                        except Exception as e:
                            print(f"Error copying folder {source_folder} to {dest_folder}: {e}")
                            row_index += 1
                            break
                except Exception:
                    # This handles the re-raised PermissionError after retries
                    row_index += 1
                    continue
            else:
                print(f"Destination folder already exists: {dest_folder}. Skipping copying.")

            if os.path.isdir(dest_folder):
                for filename in os.listdir(dest_folder):
                    if old_word in filename:
                        new_filename = filename.replace(old_word, new_word)
                        try:
                            # Renaming files within the destination
                            os.rename(os.path.join(dest_folder, filename), os.path.join(dest_folder, new_filename))
                            print(f"Renamed file {filename} to {new_filename} in {dest_folder}")
                        except Exception as e:
                            print(f"Could not rename file {filename}: {e}")

                sheet_name = os.path.basename(os.path.normpath(dest_folder))
                if len(sheet_name) > 31:
                    sheet_name = sheet_name[:31]
                
                if sheet_name in workbook.sheetnames:
                    sheet = workbook[sheet_name]
                else:
                    sheet = workbook.create_sheet(sheet_name)

                # Add headers
                sheet.cell(row=1, column=1, value="Destination Folder")
                sheet.cell(row=1, column=2, value="File Name")
                
                # Populate the sheet with folder and file names and hyperlinks
                row_num = 2
                for file in os.listdir(dest_folder):
                    file_path = os.path.join(dest_folder, file)
                    if os.path.isfile(file_path):
                        sheet.cell(row=row_num, column=1, value=dest_folder)
                        cell = sheet.cell(row=row_num, column=2, value=file)
                        cell.hyperlink = file_path
                        cell.style = "Hyperlink"
                        row_num += 1
        row_index += 1

    try:
        workbook.save(output_file_path)
        print(f"CRL Report saved to {output_file_path}")
    except Exception as e:
        print(f"Error saving CRL report: {e}")

# === FILE EXPORT FUNCTIONS ===

def export_files_by_keyword(excel_file, sheet_name, destination_base, keyword):
    """
    Copies files containing a specific keyword from source folders listed in Excel
    to a new destination folder.
    """
    print(f"Starting export for files containing '{keyword}'...")
    
    if not os.path.exists(destination_base):
        os.makedirs(destination_base)
        print(f"Created destination directory: {destination_base}")

    try:
        df = safe_read_excel(excel_file, sheet_name=sheet_name)
    except Exception as e:
        print(f"Error reading Excel file {excel_file} [Sheet: {sheet_name}]: {e}")
        return

    if 'Destination' not in df.columns:
        print(f"Error: 'Destination' column not found in sheet '{sheet_name}'.")
        return

    for index, row in df.iterrows():
        source_folder = row['Destination']
        if not source_folder or not os.path.isdir(source_folder):
            print(f"Skipping row {index+2}: Source folder '{source_folder}' is invalid or does not exist.")
            continue
            
        try:
            for file in os.listdir(source_folder):
                if keyword.lower() in file.lower():
                    source_file = os.path.join(source_folder, file)
                    destination_file = os.path.join(destination_base, file)
                    
                    # Added retry logic for export copy
                    for attempt in range(MAX_RETRIES):
                        try:
                            shutil.copy2(source_file, destination_file)
                            print(f"Copied '{source_file}' to '{destination_file}'")
                            break # Success, break out of retry loop
                        except PermissionError as e:
                            print(f"⚠️ Export Copy Permission Error on attempt {attempt + 1}: {e}")
                            if prompt_unlock_file(source_file):
                                time.sleep(RETRY_DELAY)
                                continue
                            print(f"Skipped file due to lock: '{source_file}'")
                            break # Skip this file and continue with others
                        except Exception as e:
                            print(f"Could not copy file '{source_file}': {e}")
                            break # Other failure, move to next file

        except Exception as e:
            print(f"Could not process folder '{source_folder}': {e}")


# === MAIN APPLICATION MENU ===

def menu():
    """Displays the main menu and returns the user's choice."""
    print("\n" + "="*30)
    print("  AUTOMATION SCRIPT SELECTOR")
    print("="*30)
    print("\n--- Weekly Report Options ---")
    print("  1. Generate Weekly Reports")
    print("  2. Send Weekly Report Emails")
    print("  3. Run Full Weekly Report Process (Generate & Email)")
    print("\n--- Monthly Report Options ---")
    print("  4. Gen Month Rep - Copy, Rename, and Link Files")
    print("\n--- File Export Options ---")
    print("  5. Export IGT Files")
    print("  6. Export INV Files")
    print("\n--- Regeneration Options ---")
    print("  7. Regenerate Weekly Report Links File")
    print("  8. Regenerate Monthly Report Links File")
    print("\n--- Other ---")
    print("  9. Exit")
    print("-" * 30)
    choice = input("Enter your choice [1-9]: ").strip()
    return choice

def main():
    """Main function to run the application."""
    while True:
        choice = menu()
        if choice == '1':
            print("\nStarting: Generate Weekly Reports...")
            process_weekly_reports(MASTER_INPUT_FILE, WGR_INPUT_SHEET, WEEKLY_REPORT_OUTPUT_PATH, DATE_CELL_TO_UPDATE)
            print("Finished: Generate Weekly Reports.")
        elif choice == '2':
            print("\nStarting: Send Weekly Report Emails...")
            send_emails(MASTER_INPUT_FILE, EMAIL_SHEET_NAME, WEEKLY_REPORT_OUTPUT_PATH)
            print("Finished: Send Weekly Report Emails.")
        elif choice == '3':
            print("\nStarting: Full Weekly Report Process...")
            process_weekly_reports(MASTER_INPUT_FILE, WGR_INPUT_SHEET, WEEKLY_REPORT_OUTPUT_PATH, DATE_CELL_TO_UPDATE)
            send_emails(MASTER_INPUT_FILE, EMAIL_SHEET_NAME, WEEKLY_REPORT_OUTPUT_PATH)
            print("Finished: Full Weekly Report Process.")
        elif choice == '4':
            print("\nStarting: Copy, Rename, and Link Files...")
            process_copy_rename_link(MASTER_INPUT_FILE, MGR_INPUT_SHEET, CRL_OUTPUT_PATH)
            print("Finished: Copy, Rename, and Link Files.")
        elif choice == '5':
            print("\nStarting: Export IGT Files...")
            export_files_by_keyword(MASTER_INPUT_FILE, MGR_INPUT_SHEET, IGT_EXPORT_DESTINATION, "igt")
            print("Finished: Export IGT Files.")
        elif choice == '6':
            print("\nStarting: Export INV Files...")
            export_files_by_keyword(MASTER_INPUT_FILE, MGR_INPUT_SHEET, INV_EXPORT_DESTINATION, "inv")
            print("Finished: Export INV Files.")
        elif choice == '7':
            print("\nStarting: Regenerate Weekly Report Links File...")
            process_weekly_reports(MASTER_INPUT_FILE, WGR_INPUT_SHEET, WEEKLY_REPORT_OUTPUT_PATH, DATE_CELL_TO_UPDATE)
            print("Finished: Regenerate Weekly Report Links File.")
        elif choice == '8':
            print("\nStarting: Regenerate Monthly Report Links File...")
            process_copy_rename_link(MASTER_INPUT_FILE, MGR_INPUT_SHEET, CRL_OUTPUT_PATH)
            print("Finished: Regenerate Monthly Report Links File.")
        elif choice == '9':
            print("Exiting application.")
            break
        else:
            print("Invalid choice. Please select a valid option.")

if __name__ == "__main__":
    main()