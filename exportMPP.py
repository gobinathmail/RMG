import pandas as pd
import shutil
import os

def copy_files_with_mpp(source_folder, destination_folder):
  """
  Copies files containing 'mpp' (case-insensitive) from the source folder to the destination folder.

  Args:
    source_folder: The path to the source folder.
    destination_folder: The path to the destination folder.
  """

  try:
    for file in os.listdir(source_folder):
      if "mpp" in file.lower():
        source_file = os.path.join(source_folder, file)
        destination_file = os.path.join(destination_folder, file)
        shutil.copy2(source_file, destination_file)
  except FileNotFoundError as e:
    print(f"Error: File or directory not found: {e}")
  except PermissionError as e:
    print(f"Error: Permission denied: {e}")
  except Exception as e:
    print(f"Unexpected error: {e}")

def main():
  excel_file = "C:\\Script\\rmg\\CP-Ren-UL.xlsx"
  destination_base = "C:\\Office\\ATOS\\zzMPPTemp"

  df = pd.read_excel(excel_file, sheet_name='Active')

  for index, row in df.iterrows():
    source_folder = row['Destination']
    copy_files_with_mpp(source_folder, destination_base)

if __name__ == "__main__":
  main()