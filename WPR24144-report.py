import openpyxl
import smtplib
import ssl
import getpass
import datetime
import os
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

# --- CONFIGURATION ---
SMTP_SERVER = "smtp.office365.com"
SMTP_PORT = 587

# EXACT FILE PATH (Using raw string 'r' to handle backslashes)
EXCEL_FILE = r"C:\Office\ATOS\GB741656000_WPR0024144-Vulnerability Simplification - Documents\Project Execution\RMG Revised Server Deployment List v2 15.09.25_Tracking Sheet v2.xlsm"

DATA_SHEET_NAME = "Burnchart"
EMAIL_LIST_SHEET = "emailid"
# --- END CONFIGURATION ---

def get_recipients(workbook):
    """
    Reads email addresses from Column A of the 'emailid' sheet.
    Assumes Row 1 is a header.
    """
    emails = []
    if EMAIL_LIST_SHEET not in workbook.sheetnames:
        print(f"Warning: '{EMAIL_LIST_SHEET}' sheet not found.")
        return []

    sheet = workbook[EMAIL_LIST_SHEET]
    # Iterate through Column A, starting at row 2
    for row in sheet.iter_rows(min_row=2, min_col=1, max_col=1, values_only=True):
        email = row[0]
        if email and isinstance(email, str) and "@" in email:
            emails.append(email.strip())
    
    # Remove duplicates and empty strings
    return list(set(emails))

def get_sheet_as_html(workbook):
    """
    Extracts data from the Burnchart sheet and converts to HTML table.
    """
    if DATA_SHEET_NAME not in workbook.sheetnames:
        print(f"Error: Sheet '{DATA_SHEET_NAME}' not found.")
        return None
        
    sheet = workbook[DATA_SHEET_NAME]

    # CSS for a nice looking table
    html = """
    <style>
        table { border-collapse: collapse; font-family: Arial, sans-serif; font-size: 12px; width: 100%; }
        th { background-color: #0056b3; color: white; border: 1px solid #ddd; padding: 8px; text-align: left; }
        td { border: 1px solid #ddd; padding: 8px; text-align: left; }
        tr:nth-child(even) { background-color: #f2f2f2; }
    </style>
    <table>
    """

    # Convert rows to HTML
    for row in sheet.iter_rows(values_only=True):
        # Skip completely empty rows
        if not any(row): continue 
        
        html += "<tr>"
        for cell in row:
            cell_val = str(cell) if cell is not None else ""
            html += f"<td>{cell_val}</td>"
        html += "</tr>"

    html += "</table>"
    return html

def send_email(sender_email, sender_password, recipients, html_content):
    try:
        today_str = datetime.date.today().strftime("%Y-%m-%d")
        
        msg = MIMEMultipart("alternative")
        msg["Subject"] = f"Daily Status Report: Burnchart Dashboard - {today_str}"
        msg["From"] = sender_email
        msg["To"] = ", ".join(recipients)

        html_body = f"""
        <html>
        <body>
            <p>Hi Team,</p>
            <p>Here is the daily status report from the 'Burnchart' dashboard.</p>
            <br>
            {html_content}
            <br>
            <p><i>This is an automated report sent via Python.</i></p>
        </body>
        </html>
        """
        msg.attach(MIMEText(html_body, "html"))

        context = ssl.create_default_context()
        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
            server.starttls(context=context)
            server.login(sender_email, sender_password)
            server.sendmail(sender_email, recipients, msg.as_string())
            
        print(f"Successfully sent email to {len(recipients)} recipients.")
        return True

    except Exception as e:
        print(f"Failed to send email: {e}")
        return False

def main():
    print(f"--- Searching for File ---")
    print(f"Path: {EXCEL_FILE}")
    
    if not os.path.exists(EXCEL_FILE):
        print("\nERROR: The Excel file was not found at the specified path.")
        print("Please check the file path in the script configuration.")
        return

    try:
        wb = openpyxl.load_workbook(EXCEL_FILE, data_only=True)
        print("File loaded successfully.")
    except Exception as e:
        print(f"Error loading workbook: {e}")
        return

    # 1. Get Data
    print("Extracting Burnchart data...")
    html_table = get_sheet_as_html(wb)
    if not html_table:
        return

    # 2. Get Recipients
    print("Extracting Recipient list...")
    recipients = get_recipients(wb)
    if not recipients:
        print("No valid recipients found in 'emailid' sheet.")
        return
    print(f"Found recipients: {recipients}")

    # 3. Send Email
    print("\n--- Email Login ---")
    user_email = input("Enter your email address: ")
    user_pass = getpass.getpass("Enter your password: ")

    print("Sending email...")
    send_email(user_email, user_pass, recipients, html_table)
    print("Done.")

if __name__ == "__main__":
    main()