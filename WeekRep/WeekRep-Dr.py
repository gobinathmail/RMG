
import os
import shutil
import pandas as pd
import openpyxl
import re
from datetime import datetime
import win32com.client as win32

# === CONFIGURATION ===
EXCEL_INPUT_PATH = r'C:\Script\rmg\WeekRep\GenWeeklyRep.xlsx'
REPORT_OUTPUT_PATH = r'C:\Office\OneDrive - ATOS\Desktop\1_WK-Prolinks.xlsx'
EMAIL_INPUT_FILE = r"C:\Script\rmg\WeekRep\Email_ID.xlsx"
EMAIL_SHEET_NAME = "Email"
ATTACHMENT_SHEET = "Report"
FILE_LINK_HEADER = "File Link"
DATE_CELL_TO_UPDATE = 'C3'

def get_latest_file(folder_path):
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
    dt = pd.to_datetime(date_input)
    return f"{dt.strftime('%Y-%m-%d')}_Week{dt.isocalendar()[1]}"

def clean_old_prefix(filename):
    cleaned = re.sub(r'(-)?\d{4}-\d{2}-\d{2}_Week\d{1,2}(-)?', '-', filename).strip('-')
    return re.sub(r'-+', '-', cleaned).strip('-')

def rename_file_cleanly(file_path, new_date_input):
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

def process_excel(input_path, output_path, date_cell='A1'):
    try:
        df = pd.read_excel(input_path, sheet_name=0)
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

def send_emails(email_file, report_file):
    try:
        email_wb = openpyxl.load_workbook(email_file)
        email_sheet = email_wb[EMAIL_SHEET_NAME]
    except Exception as e:
        print(f"Error loading email file: {e}")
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
            mail.Send()
            print(f"Sent: {to_email} ({ref})")
        except Exception as e:
            print(f"Failed to send to {to_email}: {e}")
    email_wb.close()
    report_wb.close()

def menu():
    print("\n=== Weekly Report Automation ===")
    print("1. Generate Weekly Reports")
    print("2. Send Emails Only")
    print("3. Run Full Process (Reports + Emails)")
    print("4. Exit")
    choice = input("Enter your choice [1/2/3/4]: ").strip()
    return choice

def main():
    choice = menu()
    if choice == '1':
        process_excel(EXCEL_INPUT_PATH, REPORT_OUTPUT_PATH, DATE_CELL_TO_UPDATE)
    elif choice == '2':
        send_emails(EMAIL_INPUT_FILE, REPORT_OUTPUT_PATH)
    elif choice == '3':
        process_excel(EXCEL_INPUT_PATH, REPORT_OUTPUT_PATH, DATE_CELL_TO_UPDATE)
        send_emails(EMAIL_INPUT_FILE, REPORT_OUTPUT_PATH)
    elif choice == '4':
        print("Exiting.")
    else:
        print("Invalid choice.")

if __name__ == "__main__":
    main()
