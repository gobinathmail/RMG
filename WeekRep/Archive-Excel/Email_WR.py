import os
import openpyxl
import win32com.client as win32

# === Input Excel file ===
INPUT_FILE = r"C:\Script\rmg\WeekRep\Email_Input.xlsx"

# Load workbook
try:
    wb = openpyxl.load_workbook(INPUT_FILE)
    sheet = wb.active
except Exception as e:
    print(f"Error opening Excel file: {e}")
    exit(1)

# Start Outlook
try:
    outlook = win32.Dispatch("Outlook.Application")
except Exception as e:
    print(f"Outlook not available: {e}")
    exit(1)

# Process each row from row 2 onward
for row in sheet.iter_rows(min_row=2, values_only=True):
    attachment_path, to_email, cc_email = row

    # Skip rows with missing critical fields
    if not attachment_path or not to_email:
        print(f"Skipping row due to missing data: {row}")
        continue

    attachment_path = str(attachment_path).strip()
    to_email = str(to_email).strip()
    cc_email = str(cc_email).strip() if cc_email else ""

    # Check that attachment exists
    if not os.path.isfile(attachment_path):
        print(f"Attachment not found: {attachment_path}")
        continue

    filename = os.path.basename(attachment_path)

    # Create and send email
    try:
        mail = outlook.CreateItem(0)  # 0 = olMailItem
        mail.To = to_email
        mail.CC = cc_email
        mail.Subject = f"Weekly Report: {filename}"
        mail.Body = f"Please find the Attached Weekly Report with Filename {filename}"
        mail.Attachments.Add(attachment_path)
        mail.Send()
        print(f"✅ Sent to: {to_email} | CC: {cc_email} | Attachment: {filename}")
    except Exception as e:
        print(f"❌ Failed to send to {to_email}: {e}")
