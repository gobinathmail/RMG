import os
import shutil
import pandas as pd
import openpyxl
from datetime import datetime
import re

def get_latest_file(folder_path):
    all_files = [
        os.path.join(folder_path, f)
        for f in os.listdir(folder_path)
        if os.path.isfile(os.path.join(folder_path, f))
    ]
    if not all_files:
        print(f"No files found in: {folder_path}")
        return None
    return max(all_files, key=os.path.getmtime)

def generate_new_prefix(date_input):
    dt = pd.to_datetime(date_input)
    week_number = dt.isocalendar()[1]
    return f"{dt.strftime('%Y-%m-%d')}_Week{week_number}"

def clean_old_prefix(filename):
    """
    Removes any old date-week prefix like '-05-22_Week21' or '2025-05-22_Week21-' from the filename.
    """
    return re.sub(r'(-)?\d{4}-\d{2}-\d{2}_Week\d{1,2}(-)?', '-', filename).strip('-')

def rename_file_cleanly(file_path, new_date_input):
    folder = os.path.dirname(file_path)
    filename = os.path.basename(file_path)
    name_part, ext = os.path.splitext(filename)

    new_prefix = generate_new_prefix(new_date_input)
    cleaned_name = clean_old_prefix(name_part)
    cleaned_name = re.sub(r'-+', '-', cleaned_name).strip('-')

    new_filename = f"{new_prefix}-{cleaned_name}{ext}"
    new_file_path = os.path.join(folder, new_filename)

    shutil.copy2(file_path, new_file_path)
    print(f"Copied and renamed: {filename} → {new_filename}")
    return new_file_path, filename, new_filename

def process_excel(excel_file, report_excel_path):
    # ✅ Read only the first (active) worksheet
    df = pd.read_excel(excel_file, sheet_name=0)

    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Report"
    sheet.append(["Source Folder", "Original Filename", "Renamed Filename", "File Link"])

    for index, row in df.iterrows():
        source_folder = row.get('Source')
        date_str = row.get('Date')

        if not (source_folder and date_str):
            print(f"Skipping row {index + 1}: Missing Source or Date")
            continue

        if not os.path.isdir(source_folder):
            print(f"Source folder does not exist: {source_folder}")
            continue

        latest_file = get_latest_file(source_folder)
        if not latest_file:
            continue

        new_file_path, original_name, new_name = rename_file_cleanly(latest_file, date_str)

        # Add to Excel log
        row_num = sheet.max_row + 1
        sheet.cell(row=row_num, column=1, value=source_folder)
        sheet.cell(row=row_num, column=2, value=original_name)
        sheet.cell(row=row_num, column=3, value=new_name)
        sheet.cell(row=row_num, column=4, value=new_file_path)
        sheet.cell(row=row_num, column=4).hyperlink = new_file_path

    workbook.save(report_excel_path)
    print(f"\n✅ Report saved to: {report_excel_path}")

def new_func():
    return "Active"

# === USAGE ===
excel_input_path = r'C:\Script\rmg\WeekRep\GenWeeklyRep.xlsx'
report_output_path = r'C:\Office\OneDrive - ATOS\Desktop\1_WK-Prolinks.xlsx'

process_excel(excel_input_path, report_output_path)
