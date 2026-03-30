import os
import shutil
import pandas as pd
import openpyxl
from datetime import datetime
import re

def get_latest_file(folder_path):
    """
    Finds the most recently modified file in the given folder path.

    Args:
        folder_path (str): The path to the folder to search.

    Returns:
        str or None: The full path to the latest file, or None if no files are found.
    """
    try:
        # Check if the folder exists and is a directory before listing
        if not os.path.isdir(folder_path):
            print(f"Error: Folder does not exist or is not a directory: {folder_path}")
            return None

        all_files = [
            os.path.join(folder_path, f)
            for f in os.listdir(folder_path)
            if os.path.isfile(os.path.join(folder_path, f))
        ]
        if not all_files:
            print(f"No files found in: {folder_path}")
            return None
        return max(all_files, key=os.path.getmtime)
    except AttributeError as e:
        print(f"Critical Error: 'os.listdir' function not found in 'ntpath' module. This suggests a problem with your Python installation or environment. Error: {e}")
        print("Please try reinstalling Python or checking your environment variables.")
        return None
    except FileNotFoundError:
        print(f"Error: The specified folder was not found: {folder_path}")
        return None
    except PermissionError:
        print(f"Error: Permission denied when trying to access folder: {folder_path}")
        return None
    except Exception as e:
        print(f"An unexpected error occurred while listing files in {folder_path}: {e}")
        return None

def generate_new_prefix(date_input):
    """
    Generates a new file prefix based on the input date (YYYY-MM-DD_WeekWW).

    Args:
        date_input (str or datetime): The date string or datetime object.

    Returns:
        str: The generated prefix.
    """
    dt = pd.to_datetime(date_input)
    week_number = dt.isocalendar()[1]
    return f"{dt.strftime('%Y-%m-%d')}_Week{week_number}"

def clean_old_prefix(filename):
    """
    Removes any old date-week prefix (e.g., '2025-05-22_Week21-') from the filename.

    Args:
        filename (str): The original filename.

    Returns:
        str: The filename with the old prefix removed.
    """
    # This regex looks for an optional hyphen, followed by YYYY-MM-DD_WeekWW,
    # followed by an optional hyphen.
    cleaned_name = re.sub(r'(-)?\d{4}-\d{2}-\d{2}_Week\d{1,2}(-)?', '-', filename).strip('-')
    # Ensure no multiple hyphens remain
    return re.sub(r'-+', '-', cleaned_name).strip('-')

def rename_file_cleanly(file_path, new_date_input):
    """
    Copies and renames a file by adding a new date-week prefix and cleaning old ones.

    Args:
        file_path (str): The full path to the original file.
        new_date_input (str or datetime): The date to use for the new prefix.

    Returns:
        tuple: A tuple containing:
            - str: The full path to the newly copied and renamed file.
            - str: The original filename.
            - str: The new filename.
    """
    folder = os.path.dirname(file_path)
    filename = os.path.basename(file_path)
    name_part, ext = os.path.splitext(filename)

    new_prefix = generate_new_prefix(new_date_input)
    cleaned_name = clean_old_prefix(name_part)

    new_filename = f"{new_prefix}-{cleaned_name}{ext}"
    new_file_path = os.path.join(folder, new_filename)

    # Use shutil.copy2 to copy the file and preserve metadata
    shutil.copy2(file_path, new_file_path)
    print(f"Copied and renamed: {filename} → {new_filename}")
    return new_file_path, filename, new_filename

def process_excel(excel_input_path, report_output_path, date_cell_to_update='A1'):
    """
    Reads an input Excel file, processes folders and dates, copies/renames files,
    updates dates in the new files, and logs results to a report Excel file.

    Args:
        excel_input_path (str): Path to the Excel file containing source folders and dates.
        report_output_path (str): Path to the Excel file where the report will be saved.
        date_cell_to_update (str): The cell (e.g., 'A1', 'B2') in the copied Excel
                                   file where the date should be updated.
    """
    # Read only the first (active) worksheet from the input Excel file
    try:
        df = pd.read_excel(excel_input_path, sheet_name=0)
    except FileNotFoundError:
        print(f"Error: Input Excel file not found at {excel_input_path}")
        return
    except Exception as e:
        print(f"Error reading input Excel file: {e}")
        return

    # Create a new workbook for the report
    report_workbook = openpyxl.Workbook()
    report_sheet = report_workbook.active
    report_sheet.title = "Report"
    # Changed the order of columns to bring 'File Link' to the first position
    report_sheet.append(["File Link", "Source Folder", "Original Filename", "Renamed Filename"])

    for index, row in df.iterrows():
        source_folder = row.get('Source')
        date_str = row.get('Date')

        if not (source_folder and pd.notna(date_str)): # Check for NaN/None in date_str
            print(f"Skipping row {index + 1}: Missing 'Source' or 'Date' data.")
            continue

        # The check for os.path.isdir(source_folder) is now handled inside get_latest_file
        # but leaving it here for clarity regarding the flow of execution.
        # It's good practice to check before calling get_latest_file if the path might be invalid.
        if not os.path.isdir(source_folder):
            print(f"Source folder does not exist: {source_folder}")
            continue

        latest_file = get_latest_file(source_folder)
        if not latest_file:
            continue

        # Convert date_str to a proper datetime object for consistent formatting
        try:
            # Ensure date_str is in a format pandas can understand
            date_to_use = pd.to_datetime(date_str)
        except Exception as e:
            print(f"Skipping row {index + 1}: Invalid date format '{date_str}'. Error: {e}")
            continue

        new_file_path, original_name, new_name = rename_file_cleanly(latest_file, date_to_use)

        # --- NEW LOGIC: Update date in the newly copied/renamed Excel file ---
        if new_file_path and os.path.exists(new_file_path):
            try:
                # Load the newly copied workbook
                copied_workbook = openpyxl.load_workbook(new_file_path)
                # Get the active sheet (or specify by name if needed, e.g., copied_workbook['Sheet1'])
                copied_sheet = copied_workbook.active

                # Format the date as a string (e.g., 'YYYY-MM-DD') for the cell
                formatted_date = date_to_use.strftime("%Y-%m-%d")
                copied_sheet[date_cell_to_update] = formatted_date

                # Save the modified workbook
                copied_workbook.save(new_file_path)
                print(f"  ✅ Updated cell '{date_cell_to_update}' in '{new_name}' with date: {formatted_date}")
            except Exception as e:
                print(f"  ❌ Error updating date in '{new_name}' (cell {date_cell_to_update}): {e}")
        else:
            print(f"  ⚠️ Could not find the newly created file '{new_name}' to update date.")
        # --- END NEW LOGIC ---

        # Add to Excel report log - Adjusted column indices to match the new header order
        row_num = report_sheet.max_row + 1
        cell_link = report_sheet.cell(row=row_num, column=1, value=new_file_path) # File Link is now column 1
        cell_link.hyperlink = new_file_path
        cell_link.style = "Hyperlink" # Apply hyperlink style for visual indication

        report_sheet.cell(row=row_num, column=2, value=source_folder) # Source Folder is now column 2
        report_sheet.cell(row=row_num, column=3, value=original_name) # Original Filename is now column 3
        report_sheet.cell(row=row_num, column=4, value=new_name)      # Renamed Filename is now column 4


    try:
        report_workbook.save(report_output_path)
        print(f"\n✅ Report saved to: {report_output_path}")
    except Exception as e:
        print(f"\n❌ Error saving report to {report_output_path}: {e}")


# === USAGE ===
# Define the path to your input Excel file (e.g., GenWeeklyRep.xlsx)
excel_input_path = r'C:\Script\rmg\WeekRep\GenWeeklyRep.xlsx'

# Define the path for the output report Excel file (e.g., 1_WK-Prolinks.xlsx)
report_output_path = r'C:\Office\OneDrive - ATOS\Desktop\1_WK-Prolinks.xlsx'

# Define the cell in the *newly copied Excel file* where the date should be updated.
# For example, 'A1', 'B5', etc.
cell_to_update_date = 'C3'

if __name__ == "__main__":
    # Ensure openpyxl is installed: pip install openpyxl
    try:
        process_excel(excel_input_path, report_output_path, cell_to_update_date)
    except ImportError:
        print("Error: 'openpyxl' or 'pandas' library not found.")
        print("Please install them using: pip install openpyxl pandas")
    except Exception as e:
        print(f"An unexpected error occurred during execution: {e}")

