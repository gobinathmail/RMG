import os
import openpyxl
import win32com.client as win32

# === Input files ===
EMAIL_INPUT_FILE = r"C:\Script\rmg\WeekRep\Email_ID.xlsx"
EMAIL_SHEET_NAME = "Email"
ATTACHMENT_FILE = r"C:\Office\OneDrive - ATOS\Desktop\1_WK-Prolinks.xlsx"
ATTACHMENT_SHEET = "Report"
FILE_LINK_HEADER = "File Link"

# Load email input workbook and specific sheet
try:
    email_wb = openpyxl.load_workbook(EMAIL_INPUT_FILE)
    email_sheet = email_wb[EMAIL_SHEET_NAME]
except Exception as e:
    print(f"Error opening Email Input file or sheet: {e}")
    exit(1)

# Load attachment path workbook
# Use data_only=True to read cell values as displayed, not formulas
try:
    attach_wb = openpyxl.load_workbook(ATTACHMENT_FILE, data_only=True)
    attach_sheet = attach_wb[ATTACHMENT_SHEET]
except Exception as e:
    print(f"Error opening Attachment file: {e}")
    exit(1)

# Find the "File Link" column index
file_link_col = None
# Iterate over the first row to find the header
for idx, cell_value in enumerate(attach_sheet.iter_rows(min_row=1, max_row=1, values_only=True).__next__()): # Using __next__() to get the first row values
    if cell_value and str(cell_value).strip().lower() == FILE_LINK_HEADER.lower():
        file_link_col = idx
        break

if file_link_col is None:
    print(f"❌ 'File Link' column not found in sheet '{ATTACHMENT_SHEET}'")
    exit(1)

# Read all file links into a list
file_links = []
# Start from the second row (min_row=2)
for row in attach_sheet.iter_rows(min_row=2, values_only=True):
    # Ensure the row has enough columns before accessing file_link_col
    if row and len(row) > file_link_col:
        file_link = row[file_link_col]
        if file_link:
            # os.path.normpath helps standardize paths (e.g., handles forward/backward slashes)
            file_links.append(os.path.normpath(str(file_link).strip()))

# Start Outlook
try:
    outlook = win32.Dispatch("Outlook.Application")
    # You might want to get the MAPI namespace for more advanced features,
    # but for simple sending, Application object is enough.
    # namespace = outlook.GetNamespace("MAPI")
except Exception as e:
    print(f"Outlook not available: {e}")
    exit(1)

# Process each row in the email input
for row in email_sheet.iter_rows(min_row=2, values_only=True):
    if not row or all(cell is None for cell in row):
        continue  # Skip entirely empty rows

    # Ensure there are enough columns before unpacking
    if len(row) < 3:
        print(f"Skipping row due to insufficient columns (expected at least 3, got {len(row)}): {row}")
        continue

    # Unpack values, safely handling potential None for cc_email
    reference_wpr = str(row[0]).strip() if row[0] is not None else ""
    to_email = str(row[1]).strip() if row[1] is not None else ""
    cc_email = str(row[2]).strip() if row[2] is not None else "" # row[2] could be None

    if not reference_wpr or not to_email:
        print(f"Skipping row due to missing Reference WPR or To Email: {row}")
        continue

    # Find the file link that contains the ReferenceWPR
    attachment_path = None
    for link in file_links:
        # Using os.path.basename to extract filename from path, then check if reference_wpr is in it
        if reference_wpr.lower() in os.path.basename(link).lower(): # Use .lower() for case-insensitive comparison
            attachment_path = link
            break

    if not attachment_path or not os.path.isfile(attachment_path):
        print(f"❌ Attachment not found or path invalid for {reference_wpr}: {attachment_path}")
        continue

    filename = os.path.basename(attachment_path)

    # Create and send email with Outlook signature
    try:
        mail = outlook.CreateItem(0) # 0 for olMailItem
        mail.To = to_email
        mail.CC = cc_email
        mail.Subject = f"Weekly Report: {filename}"

        # Get Outlook's default signature FIRST
        # This usually requires calling Display() or accessing GetInspector.WordEditor.
        # Simplest way is to call Display() briefly and then retrieve HTMLBody
        mail.Display() # Temporarily display to load signature

        signature = mail.HTMLBody # Get the signature content
        mail.Attachments.Add(attachment_path) # Add attachment BEFORE setting HTMLBody

        # Construct the custom message
        custom_message = (
            f"<p>Dear Team,</p>"
            f"<p>Please find the attached Weekly Report: <b>{filename}</b>.</p>"
            f"<br>"
        )

        # Set the HTMLBody to your custom message + the retrieved signature
        mail.HTMLBody = custom_message + signature

        # Now send the email
        mail.Send()
        print(f"✅ Email sent to: {to_email} | CC: {cc_email} | Attachment: {filename}")

    except Exception as e:
        print(f"❌ Failed to send email for {to_email}: {e}")

# Closing workbooks (optional, as script exits, but good practice if more code followed)
email_wb.close()
attach_wb.close()

print("\nScript finished.")