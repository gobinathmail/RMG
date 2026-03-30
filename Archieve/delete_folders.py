import os
import shutil


folder_paths = [
"C:\\Office\\ATOS\\GB730334_WPR0016588 Tech and Legacy OS Windows 2012 Upgrade - Documents\\2. Reports\\Month End\\202408-EPS",
"C:\\Office\\ATOS\\GB735206_WPR0017018 Symantec EndPoint 709-SEP OS Upgrade - Documents\\2.Reports\\Month End\\202408-SEP",
"C:\\Office\\ATOS\\GB727552000_WPR0013959 Upgrade of Veritas Backup Exec - Documents\\2. Reports\\Month End\\202408-BKUPexec",
"C:\\Office\\ATOS\\GB737472000_WPR0018777-Decommission Servers v1 - Documents\\2.Reports\\Month End\\202408-Decom",
"C:\\Office\\ATOS\\GB737908000_WPR0018524-TLS (Transport Layer Security - Documents\\2. Reports\\Month End\\202408-TLS",
"C:\\Office\\ATOS\\GB738320000_TF- WPR0020021 - Server Decommissioning - Documents\\2.Reports\\Month End\\202408-WPR20021DTSDecom",
"C:\\Office\\ATOS\\GB728142_WPR0014798 Migrate RHH hosted File shares to Azure - Documents\\2.Reports\\Month end\\202408-RHHAzure",
"C:\\Office\\ATOS\\GB738786000_TF-WPR0020544-Event Streaming Capability - Documents\\Project Management\\Month End\\202408-EventStrm",
"C:\\Office\\ATOS\\GB738801000_TF- WPR0020453 - TODS Decommission - Rep - Documents\\Project Management\\Month End\\202408-Tods",
"C:\\Office\\ATOS\\GB736887_WPR0018879-Domain Controller Builds Within Azure - Documents\\Project Management\\Month End\\202408-DCBL"]

def delete_folder(folder_path):
    try:
        os.rmdir(folder_path)
        print(f"Deleted folder: {folder_path}")
    except OSError:
        shutil.rmtree(folder_path)
        print(f"Deleted folder and contents: {folder_path}")

for folder_path in folder_paths:
    delete_folder(folder_path)