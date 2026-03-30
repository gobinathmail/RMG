import os
import shutil
import pandas as pd
import openpyxl
import re
from datetime import datetime
import win32com.client as win32

# === CONFIGURATION ===
# Single master input file for all processes
# pip install pywin32, pip install pandas, pip install openpyxl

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

def rename_file_cleanly(file_path, new_date_input):
    """Copies a file and renames it with a new, clean prefix."""
    folder = os.path.dirname(file_path)
    filename = os.path.basename(file_path)
    name_part, ext = os.path.splitext(filename)
    new_prefix = generate_new_prefix(new_date_input)
    cleaned_name = clean_old_prefix(name_part)
    new_filename = f"{new_prefix}-{cleaned_name}{ext}"
    new_file_path = os.path.join(folder, new_filename)
    shutil.copy2(file_path, new_file_path)
    print(f"Copied: {filename} → {new_filename}")
    return new_file_path, filename, new_filename

def process_weekly_reports(input_path, input_sheet, output_path, date_cell='A1'):
    """Processes the main weekly report generation from a specific worksheet."""
    try:
        df = pd.read_excel(input_path, sheet_name=input_sheet)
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
            continue
        latest_file = get_latest_file(source_folder)
        if not latest_file:
            continue
        try:
            date = pd.to_datetime(date_str)
        except Exception as e:
            print(f"Invalid date at row {idx + 1}: {e}")
            continue
        new_file_path, orig_name, new_name = rename_file_cleanly(latest_file, date)
        try:
            wb = openpyxl.load_workbook(new_file_path)
            ws = wb.active
            ws[date_cell] = date.strftime('%Y-%m-%d')
            wb.save(new_file_path)
        except Exception as e:
            print(f"Failed to update date in {new_name}: {e}")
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
        email_wb = openpyxl.load_workbook(input_file)
        email_sheet = email_wb[email_sheet_name]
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
    for idx, val in enumerate(next(report_sheet.iter_rows(min_row=1, max_row=1, values_only=True))):
        if val and str(val).strip().lower() == FILE_LINK_HEADER.lower():
            file_link_col = idx
            break

    if file_link_col is None:
        print("No 'File Link' column found.")
        return

    for row in report_sheet.iter_rows(min_row=2, values_only=True):
        if row and len(row) > file_link_col:
            path = row[file_link_col]
            if path:
                file_links.append(os.path.normpath(str(path).strip()))

    try:
        outlook = win32.Dispatch("Outlook.Application")
    except Exception as e:
        print(f"Outlook error: {e}")
        return

    for row in email_sheet.iter_rows(min_row=2, values_only=True):
        if not row or len(row) < 3:
            continue
        ref, to_email, cc_email = (str(row[0]).strip(), str(row[1]).strip(), str(row[2] or '').strip())
        if not ref or not to_email:
            continue

        match_path = next((link for link in file_links if ref.lower() in os.path.basename(link).lower()), None)
        if not match_path or not os.path.isfile(match_path):
            print(f"No match for {ref}")
            continue

        try:
            mail = outlook.CreateItem(0)
            mail.To = to_email
            mail.CC = cc_email
            mail.Subject = f"Weekly Report: {os.path.basename(match_path)}"
            mail.Display()
            signature = mail.HTMLBody
            mail.Attachments.Add(match_path)
            message = f"<p>Dear Team,</p><p>Attached is your Weekly Report: <b>{os.path.basename(match_path)}</b>.</p><br>"
            mail.HTMLBody = message + signature
            mail.Send() # This is commented out to prevent accidental sending during testing #mail.display()
            print(f"Email for {to_email} ({ref}) has been prepared and displayed.")
        except Exception as e:
            print(f"Failed to create or send email to {to_email}: {e}")
    
    email_wb.close()
    report_wb.close()


# === MONTHLY REPORT (COPY, RENAME, LINK) FUNCTIONS ===

def process_copy_rename_link(input_file, input_sheet, output_file_path):
    """Copies folders, renames files, and creates an Excel report with hyperlinks."""
    try:
        df = pd.read_excel(input_file, sheet_name=input_sheet)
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
                    shutil.copytree(source_folder, dest_folder)
                    print(f"Created destination folder: {dest_folder}")
                except Exception as e:
                    print(f"Error copying folder {source_folder} to {dest_folder}: {e}")
                    row_index += 1
                    continue
            else:
                print(f"Destination folder already exists: {dest_folder}. Skipping copying.")

            if os.path.isdir(dest_folder):
                for filename in os.listdir(dest_folder):
                    if old_word in filename:
                        new_filename = filename.replace(old_word, new_word)
                        try:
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
        df = pd.read_excel(excel_file, sheet_name=sheet_name)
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
                    shutil.copy2(source_file, destination_file)
                    print(f"Copied '{source_file}' to '{destination_file}'")
        except Exception as e:
            print(f"Could not process folder '{source_folder}': {e}")


# === MAIN APPLICATION MENU ===

def menu():
    """Displays the main menu and returns the user's choice."""
    print("\n" + "="*30)
    print("  AUTOMATION SCRIPT SELECTOR")
    print("="*30)
    print("\n--- Weekly Report Options ---")
    print("  1. Generate Weekly Reports")
    print("  2. Send Weekly Report Emails")
    print("  3. Run Full Weekly Report Process (Generate & Email)")
    print("\n--- Monthly Report Options ---")
    print("  4. Gen Month Rep - Copy, Rename, and Link Files")
    print("\n--- File Export Options ---")
    print("  5. Export IGT Files")
    print("  6. Export INV Files")
    print("\n--- Regeneration Options ---")
    print("  7. Regenerate Weekly Report Links File")
    print("  8. Regenerate Monthly Report Links File")
    print("\n--- Other ---")
    print("  9. Exit")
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

