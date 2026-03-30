import os
import shutil

def pin_folders_to_quickaccess(excel_file, sheet_name):
  """
  This function reads folder paths from a specified sheet in an Excel file and attempts to pin them to Quick Access by moving them to the Quick Access folder.

  Args:
      excel_file (str): Path to the Excel file containing folder paths.
      sheet_name (str): Name of the sheet with folder paths.
  """
  # Load workbook using openpyxl (optional, replace with preferred library)
  from openpyxl import load_workbook
  wb = load_workbook(excel_file)
  sheet = wb[sheet_name]

  # Extract folder paths (assuming paths are in column A)
  folder_paths = []
  for row in sheet.iter_rows(min_row=2):  # Skip header row (assuming row 1)
      folder_path = row[0].value  # Assuming column A (index 0)
      if folder_path:  # Check for empty cells
          folder_paths.append(folder_path)

  # Pin folders to Quick Access (attempt)
  for path in folder_paths:
      if not os.path.isdir(path):
          print(f"Skipping invalid path: {path}")
          continue  # Skip invalid paths
      try:
          # Get the desktop folder
          desktop_folder = os.path.expanduser("~\\Desktop")
          # Assuming Quick Access folder is within desktop (might vary)
          quick_access_folder = os.path.join(desktop_folder, "Quick Access")
          # Move the folder to Quick Access (might not work consistently)
          shutil.move(path, quick_access_folder)
          print(f"Pinned folder: {path}")
      except Exception as e:
          print(f"Error pinning folder: {path} - {e}")

# Example usage
excel_file = r"C:/Script/rmg/pin-dir.xlsx"
sheet_name = "Active"

# Call the function to read paths from Excel and pin folders
pin_folders_to_quickaccess(excel_file, sheet_name)

print("Pinning completed (if successful).")