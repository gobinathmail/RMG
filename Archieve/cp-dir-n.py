import pandas as pd
import shutil

# Excel file path
excel_file = r'c:\script\rmg\cp-dir-n.xlsx'

# List of selected worksheet names or indices
selected_sheets = ['Active']  # Update with your selected sheet names

# Iterate through selected worksheets
for sheet in selected_sheets:
    df = pd.read_excel(excel_file, sheet_name=sheet)

    # Iterate through each row in the selected worksheet
    for index, row in df.iterrows():
        source_folder = row['Source']  # Source folder path
        dest_folder = row['Destination']  # Destination folder path

        # Copy the source folder to the destination folder
        shutil.copytree(source_folder, dest_folder)

print("Folders copied successfully.")
