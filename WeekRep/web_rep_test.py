from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException, WebDriverException, NoAlertPresentException, NoSuchWindowException
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options as EdgeOptions
from selenium.webdriver.common.window import WindowTypes # Import WindowTypes for clarity
import time
import os
import pandas as pd
import re
import logging

# --- Configuration ---
EXCEL_FILE_PATH = r"C:\Office\OneDrive - ATOS\Desktop\project_links.xlsx"
COLUMN_NAME_WITH_URLS = "URLS"
DOWNLOAD_DIR = os.path.join(os.getcwd(), "reports")
EDGEDRIVER_PATH = r"C:\tools\edgedriver_win64\msedgedriver.exe" # Confirmed path

# --- Edge Profile Configuration (for Edge for Business) ---
USE_EXISTING_PROFILE = False # Set to True if you want to use your existing Edge profile
USER_DATA_DIR = r"C:\Users\<YourUsername>\AppData\Local\Microsoft\Edge\User Data" # REMEMBER TO REPLACE <YourUsername>
PROFILE_DIRECTORY = "Default" # Or "Profile 1", "Profile 2" etc.

# --- Logging Setup ---
logging.basicConfig(level=logging.INFO,
                    format='%(asctime)s - %(levelname)s - %(message)s',
                    handlers=[
                        logging.FileHandler(os.path.join(os.getcwd(), "script_log.log"), mode='a'), # Append to log
                        logging.StreamHandler()
                    ])
logger = logging.getLogger(__name__)

# --- Setup Download Directory ---
os.makedirs(DOWNLOAD_DIR, exist_ok=True)
logger.info(f"Reports will be downloaded to: {DOWNLOAD_DIR}")

# --- Selenium WebDriver Setup ---
edge_options = EdgeOptions()

# Set download preferences
prefs = {
    "download.default_directory": DOWNLOAD_DIR,
    "download.prompt_for_download": False,
    "download.directory_upgrade": True,
    "safeBrowse.enabled": True
}
edge_options.add_experimental_option("prefs", prefs)

# Common arguments for stability and maximizing visibility
edge_options.add_argument("--no-sandbox")
edge_options.add_argument("--disable-dev-shm-usage")
edge_options.add_argument("--start-maximized")

# --- Arguments for better stability and GPU issue mitigation ---
edge_options.add_argument("--disable-gpu")
edge_options.add_argument("--disable-extensions")
edge_options.add_experimental_option("excludeSwitches", ["enable-automation"])
edge_options.add_argument("--disable-popup-blocking")
# edge_options.add_argument("--inprivate") # Uncomment if you want to run in Incognito mode

if USE_EXISTING_PROFILE:
    logger.info(f"Attempting to use existing Edge profile: '{PROFILE_DIRECTORY}' from '{USER_DATA_DIR}'")
    edge_options.add_argument(f"user-data-dir={USER_DATA_DIR}")
    edge_options.add_argument(f"profile-directory={PROFILE_DIRECTORY}")

# Optional: Run Edge in headless mode (uncomment if needed)
# edge_options.add_argument("--headless")
# edge_options.add_argument("--window-size=1920,1080")


driver = None # Initialize driver outside try block
original_window_handle = None # To store the handle of the very first window

logger.info(f"Initializing Edge WebDriver with MSEdgeDriver from: {EDGEDRIVER_PATH}")
service = EdgeService(executable_path=EDGEDRIVER_PATH)
driver = webdriver.Edge(service=service, options=edge_options)
logger.info("WebDriver initialized successfully.")


# Get the handle of the initial browser window
original_window_handle = driver.current_window_handle

# --- Read URLs from Excel ---
logger.info(f"Reading URLs from {EXCEL_FILE_PATH}...")
project_urls = []
try:
    df = pd.read_excel(EXCEL_FILE_PATH)
    if COLUMN_NAME_WITH_URLS not in df.columns:
        raise KeyError(f"Column '{COLUMN_NAME_WITH_URLS}' not found in the Excel file.")

    for url in df[COLUMN_NAME_WITH_URLS].dropna().astype(str).tolist():
        if re.match(r"https?://\S+", url):
            project_urls.append(url)
        else:
            logger.warning(f"Skipping invalid URL format found in Excel: '{url}'")

    if not project_urls:
        logger.error("No valid URLs found in the specified column after filtering. Please check your Excel file and URL formats.")
        exit()
    logger.info(f"Found {len(project_urls)} valid URLs to process.")

except FileNotFoundError:
    logger.error(f"Error: Excel file not found at {EXCEL_FILE_PATH}. Please check the path.")
    exit()
except KeyError as e:
    logger.error(f"Error: {e}. Please check the column name.")
    exit()
except Exception as e:
    logger.error(f"An unexpected error occurred while reading the Excel file: {e}", exc_info=True)
    exit()

# --- Initial Login (on the first URL in the original tab) ---
first_url_for_login = project_urls[0] # Use the first URL for initial login
logger.info(f"Navigating to the first URL for initial login: {first_url_for_login}...")
try:
    driver.get(first_url_for_login)
    # Wait until the page title or a specific element on the login page is visible
    WebDriverWait(driver, 30).until(EC.presence_of_element_located((By.TAG_NAME, "body")))
except WebDriverException as e:
    logger.critical(f"CRITICAL ERROR: Failed to navigate to the first URL '{first_url_for_login}'. Error: {e}", exc_info=True)
    logger.critical("Ensure your MSEdgeDriver version exactly matches your Microsoft Edge browser version.")
    exit()

logger.info("\n" + "="*50)
logger.info("!!! MANUAL INTERVENTION REQUIRED !!!")
logger.info("This website likely requires authentication (login).")
logger.info("Please log in manually in the browser window that just opened.")
logger.info("The script will wait for 60 seconds for you to log in.")
logger.info("If you are already logged in via the chosen profile, the script will proceed after this wait.")
logger.info("="*50 + "\n")

time.sleep(60) # Increased wait time for manual login

# After manual login, verify you are on the expected page
try:
    # IMPORTANT: Replace 'some_dashboard_element_id' with an actual element ID/XPATH from the page *after* login
    WebDriverWait(driver, 30).until(
        EC.presence_of_element_located((By.ID, "some_dashboard_element_id")) # <--- REMEMBER TO UPDATE THIS
        # OR EC.url_contains("expected_dashboard_path")
    )
    logger.info("Login confirmed: expected element/URL found.")
except TimeoutException:
    logger.warning("Could not confirm successful login within 30 seconds after wait. Proceeding anyway, but login might have failed.")


# --- Loop through each URL and download reports in new tabs ---
for i, current_url in enumerate(project_urls):
    logger.info(f"\n--- Processing URL {i+1}/{len(project_urls)}: {current_url} ---")
    current_tab_handle = None # To store the handle of the newly opened tab for this URL

    try:
        # 1. Create a new tab
        driver.switch_to.new_window(WindowTypes.TAB)
        current_tab_handle = driver.current_window_handle
        logger.info(f"Opened new tab with handle: {current_tab_handle}")

        # 2. Navigate to the URL in the new tab
        logger.info(f"Navigating to: {current_url} in the new tab.")
        driver.get(current_url)

        # Wait for the page to fully load after navigation
        WebDriverWait(driver, 30).until(EC.presence_of_element_located((By.TAG_NAME, "body")))
        logger.info("Page loaded successfully in new tab.")

        # --- Step 1: Locate and Click the "Reporting" Link/Button ---
        logger.info("Attempting to find and click 'Reporting'...")
        reporting_element = WebDriverWait(driver, 30).until(
            EC.element_to_be_clickable((By.XPATH, "//*[contains(text(), 'Reporting')]"))
        )
        reporting_element.click()
        logger.info("Successfully clicked 'Reporting'.")

        # --- Step 2: Handle the "Reporting window" and Click "Get Report" ---
        # Check if a new window/tab for reporting has opened
        all_window_handles = driver.window_handles
        reporting_window_handle = None
        for handle in all_window_handles:
            # A new reporting window would be different from the original and the current project tab
            if handle != original_window_handle and handle != current_tab_handle:
                reporting_window_handle = handle
                break

        if reporting_window_handle:
            driver.switch_to.window(reporting_window_handle)
            logger.info("Switched to the 'Reporting' window/tab (likely a new tab).")
            WebDriverWait(driver, 15).until(EC.presence_of_element_located((By.TAG_NAME, "body")))
            logger.info("Reporting window/tab content loaded.")
        else:
            logger.info("No new window/tab for reporting detected. Assuming 'Reporting' opened a modal/overlay on the same page.")
            # We stay on the current_tab_handle in this case.

        logger.info("Attempting to find and click 'Get Report' within the reporting context...")
        # --- UPDATED: Using the specific XPath for 'Get Report' button ---
        get_report_button = WebDriverWait(driver, 30).until(
            EC.element_to_be_clickable((By.XPATH, "//span[normalize-space()='Get Report' and ./span[contains(@class, 'Excel')]]"))
        )
        get_report_button.click()
        logger.info("Successfully clicked 'Get Report' using specific XPath.")

        logger.info(f"Report download initiated for {current_url}. Checking directory: {DOWNLOAD_DIR}")
        time.sleep(15) # Give time for the download to complete

        # Close the reporting window/tab if it was distinct, and switch back to the project tab
        if reporting_window_handle and driver.current_window_handle == reporting_window_handle:
            try:
                driver.close() # Close the reporting tab
                driver.switch_to.window(current_tab_handle) # Switch back to the project URL tab
                logger.info("Closed reporting tab and switched back to project URL tab.")
            except NoSuchWindowException:
                logger.warning("Reporting tab might have closed itself. Attempting to switch back to project URL tab.")
                if current_tab_handle in driver.window_handles: # Check if the project tab is still open
                    driver.switch_to.window(current_tab_handle)
                else:
                    logger.warning("Project URL tab also seems to have closed. Cannot switch back.")
        else:
            logger.info("No separate reporting tab to close or already on project URL tab.")

    except TimeoutException as e:
        logger.error(f"Error processing {current_url}: A timeout occurred. Element not found or not clickable. {e}", exc_info=True)
        logger.info("Skipping to the next URL.")
    except NoSuchElementException as e:
        logger.error(f"Error processing {current_url}: An element was not found. {e}", exc_info=True)
        logger.info("Skipping to the next URL.")
    except Exception as e:
        logger.error(f"An unexpected error occurred while processing {current_url}: {e}", exc_info=True)
        logger.info("Skipping to the next URL.")
    finally:
        # Always attempt to close the current tab (which should be the project URL tab)
        # and switch back to the original window (login/base tab) before the next iteration.
        if driver and current_tab_handle and current_tab_handle in driver.window_handles:
            try:
                driver.close()
                logger.info(f"Closed tab for URL: {current_url}")
            except NoSuchWindowException:
                logger.warning(f"Tab for {current_url} might have already closed.")

        # After closing, switch back to the original window/tab for the next iteration
        if driver and original_window_handle in driver.window_handles:
            driver.switch_to.window(original_window_handle)
            logger.info("Switched back to the original (base) window/tab.")
        elif driver and driver.window_handles: # Fallback: switch to any remaining window
            driver.switch_to.window(driver.window_handles[0])
            logger.info("Switched to the first available window as original was not found.")
        else:
            logger.critical("No browser windows/tabs left! Script cannot continue.")
            break # Exit the loop if no windows are found

logger.info("\nAll valid URLs processed.")
logger.info(f"All reports should be downloaded to: {DOWNLOAD_DIR}")

logger.info("\n" + "="*50)
logger.info("The browser will remain open. Please close it manually when you are done.")
logger.info("Alternatively, press Enter in this console to close the browser.")
logger.info("="*50 + "\n")
input("Press Enter to close the browser...")

