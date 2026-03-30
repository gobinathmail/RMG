import pandas as pd
import os
import win32com.client as win32
from datetime import datetime
import pythoncom
import time
import pywintypes

# ==========================================
# CONFIGURATION SECTION
# ==========================================

SOURCE_FILE = r"C:\Office\ATOS\GB741656000_WPR0024144-Vulnerability Simplification - Documents\Project Execution\RMG Revised Server Deployment List v2 15.09.25_Tracking Sheet v2.xlsx"
DEST_FILE = r"C:\Office\ATOS\GB741656000_WPR0024144-Vulnerability Simplification - Documents\Project Execution\Customer_Burndown_Report.xlsx"

# TABLE NAMES (Case Sensitive)
SRC_TABLE_NP_PP = "NP_PP" 
SRC_TABLE_PROD = "prod"

# DESTINATION SHEET NAMES
DEST_SHEET_NP_PP = "Table_NP_PP"
DEST_SHEET_PROD = "Table_prod"

# Email Settings
EMAIL_RECIPIENTS = "team_lead@example.com; manager@example.com" 
EMAIL_SUBJECT = "Daily Server Deployment Update - Tables Replicated"
EMAIL_BODY = "Hi Team,\n\nPlease find attached the updated Customer Burndown Report with the latest NP_PP and Prod data synced from the master tracker.\n\nRegards,\nAutomation Script"

# ==========================================

def retry_com_call(func, retries=5, delay=2):
    """
    Wraps a COM call in a retry loop to handle 'Call rejected by callee' errors.
    """
    last_error = None
    for i in range(retries):
        try:
            return func()
        except Exception as e:
            # Check if error is "Call was rejected by callee" (error code -2147418111)
            error_str = str(e)
            if "-2147418111" in error_str or "rejected by callee" in error_str:
                print(f"   ⚠️ Excel is busy (Attempt {i+1}/{retries}). Waiting {delay}s...")
                time.sleep(delay)
                last_error = e
            else:
                raise e
    raise last_error

def get_table_data_smart(file_path, table_names):
    if not os.path.exists(file_path):
        print(f"❌ Error: Source file not found at {file_path}")
        return None

    excel_app = None
    wb = None
    opened_by_script = False
    results = {}

    try:
        # 1. Try to grab existing Excel instance
        try:
            excel_app = win32.GetActiveObject("Excel.Application")
            print("✅ Attached to existing Excel instance.")
        except Exception:
            print("Creating new Excel instance...")
            excel_app = win32.Dispatch("Excel.Application")

        excel_app.DisplayAlerts = False 
        
        # 2. Check/Open Workbook
        target_filename = os.path.basename(file_path).lower()
        found_open = False
        
        # Safe iteration over workbooks
        try:
            count = retry_com_call(lambda: excel_app.Workbooks.Count)
            if count > 0:
                for i in range(1, count + 1):
                    w = retry_com_call(lambda: excel_app.Workbooks.Item(i))
                    if w.Name.lower() == target_filename:
                        wb = w
                        found_open = True
                        print(f"✅ Found file already open: {w.Name}")
                        break
        except Exception:
            pass # Proceed to open if check fails
        
        if not found_open:
            print(f"Opening file (ReadOnly): {target_filename}...")
            # Open with retry
            wb = retry_com_call(lambda: excel_app.Workbooks.Open(Filename=file_path, ReadOnly=True))
            opened_by_script = True
            # Give it a moment to settle after opening
            time.sleep(3)

        # 3. Extract Tables
        for target_table_name in table_names:
            found = False
            print(f"Searching for Table: '{target_table_name}'...")
            
            try:
                # Get sheets count
                sheet_count = retry_com_call(lambda: wb.Worksheets.Count)
                
                for i in range(1, sheet_count + 1):
                    ws = retry_com_call(lambda: wb.Worksheets.Item(i))
                    try:
                        # Try finding table on this sheet
                        # We wrap this specific lookup in retry because this is where it failed before
                        tbl = retry_com_call(lambda: ws.ListObjects(target_table_name))
                        
                        print(f"   -> Found on sheet: '{ws.Name}'")
                        
                        # Extract Headers
                        header_rng = retry_com_call(lambda: tbl.HeaderRowRange)
                        if header_rng.Value is None:
                            headers = []
                        else:
                            headers = list(header_rng.Value[0]) 
                        
                        # Extract Data
                        data_rng = retry_com_call(lambda: tbl.DataBodyRange)
                        
                        if data_rng:
                            # Using .Value directly on large ranges can sometimes time out, 
                            # but retry wrapper helps
                            data_values = retry_com_call(lambda: data_rng.Value)
                            if data_values:
                                df = pd.DataFrame(list(data_values), columns=headers)
                            else:
                                df = pd.DataFrame(columns=headers)
                        else:
                            print(f"⚠️ Table {target_table_name} is empty.")
                            df = pd.DataFrame(columns=headers)
                        
                        results[target_table_name] = df
                        found = True
                        break 
                    except Exception:
                        continue # Not on this sheet
                
            except Exception as e:
                print(f"   Error during search: {e}")

            if not found:
                print(f"❌ Could not find table '{target_table_name}'.")
                results[target_table_name] = None

    except Exception as e:
        print(f"❌ Critical Excel Error: {e}")
        return None
    finally:
        if opened_by_script and wb:
            print("Closing workbook...")
            try:
                wb.Close(SaveChanges=False)
            except:
                pass
        
        if excel_app and opened_by_script:
            # Only quit if we started it and it's empty
            try:
                if excel_app.Workbooks.Count == 0:
                    excel_app.Quit()
            except:
                pass

    return results

def replicate_data():
    print(f"[{datetime.now()}] Starting Data Replication...")
    
    tables_to_find = [SRC_TABLE_NP_PP, SRC_TABLE_PROD]
    data_map = get_table_data_smart(SOURCE_FILE, tables_to_find)
    
    if not data_map:
        print("Failed to retrieve data.")
        return False

    df_np_pp = data_map.get(SRC_TABLE_NP_PP)
    df_prod = data_map.get(SRC_TABLE_PROD)

    if df_np_pp is None:
        print(f"❌ Missing data for {SRC_TABLE_NP_PP}")
    if df_prod is None:
        print(f"❌ Missing data for {SRC_TABLE_PROD}")
        
    if df_np_pp is None or df_prod is None:
        return False

    # Write Data to Destination
    try:
        os.makedirs(os.path.dirname(DEST_FILE), exist_ok=True)

        print(f"Writing to: {DEST_FILE}")
        if os.path.exists(DEST_FILE):
            with pd.ExcelWriter(DEST_FILE, engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                df_np_pp.to_excel(writer, sheet_name=DEST_SHEET_NP_PP, index=False)
                df_prod.to_excel(writer, sheet_name=DEST_SHEET_PROD, index=False)
        else:
            with pd.ExcelWriter(DEST_FILE, engine='openpyxl', mode='w') as writer:
                df_np_pp.to_excel(writer, sheet_name=DEST_SHEET_NP_PP, index=False)
                df_prod.to_excel(writer, sheet_name=DEST_SHEET_PROD, index=False)
                
        print("✅ Data replication successful.")
        return True

    except Exception as e:
        print(f"❌ Write Error: {e}")
        print("TIP: Ensure the destination file (Customer_Burndown_Report.xlsx) is CLOSED.")
        return False

def send_email_outlook():
    print("Preparing to send email via Outlook...")
    try:
        outlook = win32.Dispatch('outlook.application')
        mail = outlook.CreateItem(0)
        
        mail.To = EMAIL_RECIPIENTS
        mail.Subject = EMAIL_SUBJECT
        mail.Body = EMAIL_BODY
        
        if os.path.exists(DEST_FILE):
            mail.Attachments.Add(DEST_FILE)
        else:
            print("Error: Attachment file could not be found.")
            return

        mail.Send()
        print(f"Email sent successfully to {EMAIL_RECIPIENTS}")
        
    except Exception as e:
        print(f"Failed to send email: {e}")

if __name__ == "__main__":
    print("--- Starting Replication Job ---")
    pythoncom.CoInitialize()
    success = replicate_data()
    if success:
        send_email_outlook()
    print("--- Job Complete ---")