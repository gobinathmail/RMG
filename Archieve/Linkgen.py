import os
import openpyxl

def generate_excel_with_links(excel_file_path, output_file_path):
  """
  Generates an Excel file with sheets containing hyperlinks to files in folders.

  Args:
    excel_file_path: Path to the Excel file containing folder paths.
    output_file_path: Path to the output Excel file.
  """

  workbook = openpyxl.load_workbook(excel_file_path)
  sheet = workbook.active

  output_workbook = openpyxl.Workbook()

  for row in sheet.iter_rows(min_row=2, values_only=True):
    folder_path = row[0]
    sheet_name = os.path.basename(folder_path)
    output_sheet = output_workbook.create_sheet(sheet_name)

    row_num = 1
    for file in os.listdir(folder_path):
      file_path = os.path.join(folder_path, file)
      if os.path.isfile(file_path):
        output_sheet.cell(row=row_num, column=1, value=file)
        output_sheet.cell(row=row_num, column=1).hyperlink = file_path
        row_num += 1

  output_workbook.save(output_file_path)

# Example usage
excel_file_path = r'c:\script\rmg\ren-file.xlsx'
output_file_path = r"C:\Office\OneDrive - ATOS\Desktop\1111-ProjectPath"

generate_excel_with_links(excel_file_path, output_file_path)