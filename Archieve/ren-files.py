import os
import pandas as pd

def rename_files_from_excel(excel_file):
    # Read the Excel file
    df = pd.read_excel(excel_file)

    # Loop through each row in the Excel file
    for index, row in df.iterrows():
        directory = row['Directory']
        old_word = row['OldWord']
        new_word = row['NewWord']

        # Rename files in the directory
        for filename in os.listdir(directory):
            if old_word in filename:
                new_filename = filename.replace(old_word, new_word)
                os.rename(os.path.join(directory, filename), os.path.join(directory, new_filename))
                print(f"Renamed file {filename} to {new_filename}")

# Replace with the path to your Excel file
excel_file = r"C:\Script\rmg\ren-file.xlsx"

rename_files_from_excel(excel_file)