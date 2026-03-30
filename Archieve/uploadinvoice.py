import pandas as pd
import os
from office365.runtime.auth.authentication_context import AuthenticationContext
from office365.sharepoint.client_context import ClientContext
import msal

def authenticate_user():
    """
    Configures MSAL for Azure AD authentication and acquires an access token.

    Returns:
        str: Access token obtained through user authentication.
    """

    # Replace with your configuration details
    client_id = "your_client_id"
    authority = f"https://login.microsoftonline.com/your_tenant_id"
    scopes = ["https://atos365.sharepoint.com/.default"]  # Adjust scopes based on needs

    # Create MSAL application object
    app = msal.PublicClientApplication(client_id=client_id, authority=authority)

    # Initiate authentication flow
    flow = app.initiate_auth_flow(scopes=scopes)

    # Redirect user to login page (implementation dependent)
    # This script doesn't handle the user interaction directly.
    # Consider using libraries like webbrowser or integrate with a web framework.
    print(f"Navigate to this URL and complete authentication: {flow.url}")

    # You can implement logic to wait for user completion (not shown here)
    # ...

    # Once authenticated, handle callback logic (not shown here)
    # ...

    # Acquire access token from the flow result
    result = app.acquire_token_for_user(flow=flow)
    access_token = result.get("access_token")

    return access_token

def upload_file(filename, target_path, access_token):
    """
    Uploads a file to SharePoint using the provided access token.

    Args:
        filename (str): Path to the file to upload.
        target_path (str): Relative path within the SharePoint site for upload.
        access_token (str): Access token obtained from Azure AD authentication.
    """

    try:
        # Create authentication context with the access token
        ctx_auth = AuthenticationContext(site_url="https://atos365.sharepoint.com/sites/250144120")
        ctx_auth.acquire_token_for_user(username=None, password=access_token)  # Use access token for authentication
        ctx = ClientContext(site_url="https://atos365.sharepoint.com/sites/250144120", ctx_auth=ctx_auth)

        # Get target folder object
        target_folder_obj = ctx.web.get_folder_by_server_relative_url(target_path)

        # Open file in binary mode
        with open(filename, "rb") as content_file:
            file_content = content_file.read()

        # Create a new file object in target folder
        new_file = target_folder_obj.upload_file(os.path.basename(filename), file_content).execute_query()

        print(f"Uploaded '{filename}' to SharePoint.")

    except Exception as e:
        print(f"Error uploading '{filename}': {e}")

def main():
    # Read Excel file with source paths
    excel_file = r"C:\Script\rmg\CP-Ren-UL.xlsx"
    df = pd.read_excel(excel_file, sheet_name='Active')

    # Authenticate user and get access token
    access_token = authenticate_user()

    for index, row in df.iterrows():
        source_path = row['Destination']  # Assuming column name is 'Destination'

        for filename in os.listdir(source_path):
            if "INV" in filename.upper():
                full_file_path = os.path.join(source_path, filename)
                upload_file(full_file_path, target_folder="/Shared Documents/01. Monitoring/01. Change Management/Project Invoicing/2024/2024 07 July", access_token=access_token)

if __name__ == "__main__":
    main()
