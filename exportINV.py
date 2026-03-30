import pandas as pd
import shutil
import os

def copy_files_with_inv(source_folder, destination_folder):
  """
  Copies files containing 'inv' (case-insensitive) from the source folder to the destination folder.

  Args:
    source_folder: The path to the source folder.
    destination_folder: The path to the destination folder.
  """

  for file in os.listdir(source_folder):
    if "inv" in file.lower():
      source_file = os.path.join(source_folder, file)
      destination_file = os.path.join(destination_folder, file)
      shutil.copy2(source_file, destination_file)

def main():
  excel_file = "C:\\Script\\rmg\\CP-Ren-UL.xlsx"
  destination_base = "C:\\Office\\ATOS\\zzINVTemp"

  df = pd.read_excel(excel_file, sheet_name='Active')

  for index, row in df.iterrows():
    source_folder = row['Destination']
    copy_files_with_inv(source_folder, destination_base)

if __name__ == "__main__":
  main()
