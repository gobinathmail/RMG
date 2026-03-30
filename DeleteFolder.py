import os
import shutil
import subprocess

folders_to_delete = [
    r"C:\Office\ATOS\GB739955000_TF-WPR0021098-Tech Legacy Refresh 549-SP - Documents\Project Management\Week-Rep",
    # Add other paths as needed
]

for folder in folders_to_delete:
    try:
        if os.path.exists(folder):
            print(f"Processing: {folder}")

            # Take ownership
            subprocess.run(f'takeown /f "{folder}" /r /d y', shell=True, check=True)

            # Grant full control
            subprocess.run(f'icacls "{folder}" /grant administrators:F /T', shell=True, check=True)

            # Remove read-only attributes (important!)
            for root, dirs, files in os.walk(folder):
                for f in files:
                    full_path = os.path.join(root, f)
                    os.chmod(full_path, 0o777)

            # Try to delete again
            shutil.rmtree(folder)
            print(f"Deleted: {folder}")

        else:
            print(f"Not found: {folder}")
    except Exception as e:
        print(f"Error deleting {folder}: {e}")
