import pandas as pd
import shutil
import os

def copy_and_rename_files(excel_file):
    """
    Copies files from a source folder to a destination folder,
    renaming files by replacing a specific word based on instructions
    in an Excel file.

    Args:
        excel_file (str): The path to the Excel file containing
                          the copy and rename instructions.
                          The worksheet name should be "Filecopy"
                          and it should have columns named:
                          "Source", "Destination", "OldWord", "NewWord".
    """
    try:
        df = pd.read_excel(excel_file, sheet_name="Filecopy")
    except FileNotFoundError:
        print(f"Error: Excel file '{excel_file}' not found at '{excel_file}'.")
        return
    except ValueError:
        print(f"Error: Worksheet 'Filecopy' not found in '{excel_file}'.")
        return

    for index, row in df.iterrows():
        source_folder = row['Source']
        destination_folder = row['Destination']
        old_word = str(row['OldWord'])  # Convert to string to handle potential NaNs
        new_word = str(row['NewWord'])  # Convert to string to handle potential NaNs

        if not os.path.isdir(source_folder):
            print(f"Warning: Source folder '{source_folder}' does not exist. Skipping.")
            continue

        os.makedirs(destination_folder, exist_ok=True)  # Create destination if it doesn't exist

        for filename in os.listdir(source_folder):
            source_path = os.path.join(source_folder, filename)
            if os.path.isfile(source_path):
                new_filename = filename.replace(old_word, new_word)
                destination_path = os.path.join(destination_folder, new_filename)
                try:
                    shutil.copy2(source_path, destination_path)  # copy2 preserves metadata
                    print(f"Copied and renamed '{filename}' to '{new_filename}' in '{destination_folder}'.")
                except Exception as e:
                    print(f"Error copying '{filename}': {e}")

if __name__ == "__main__":
    excel_file_path = r"C:\Script\rmg\CP-Ren-UL.xlsx"
    copy_and_rename_files(excel_file_path)
    print("File copy and rename process completed.")