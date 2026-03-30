from selenium import webdriver
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options as EdgeOptions
import pandas as pd
import time
from io import StringIO

# === CONFIGURATION ===
url = "https://oneproject.myatos.net/projects/66803/highlight"
output_excel = "web_data_output.xlsx"

# === SETUP EDGE DRIVER ===
options = EdgeOptions()
options.add_argument("--headless")  # Run in background
options.add_argument("--disable-gpu")
options.add_argument("--no-sandbox")

# Automatically finds msedgedriver if it's in PATH
driver = webdriver.Edge(service=EdgeService(), options=options)

# === LOAD PAGE ===
driver.get(url)
time.sleep(10)  # Wait for JavaScript to load content

# === EXTRACT PAGE SOURCE ===
html = driver.page_source
driver.quit()


# === PARSE TABLES ===
try:
    tables = pd.read_html(StringIO(html), flavor='lxml')  # Explicitly use lxml
except ImportError:
    print("❌ Missing dependency. Please install 'lxml' using:")
    print("   pip install lxml")
    exit(1)
except ValueError as e:
    print(f"❌ Error parsing HTML: {e}")
    exit(1)

# === SAVE TO EXCEL ===
if tables:
    with pd.ExcelWriter(output_excel, engine='openpyxl') as writer:
        for i, table in enumerate(tables):
            table.to_excel(writer, sheet_name=f"Table_{i+1}", index=False)
    print(f"✅ Extracted {len(tables)} table(s) to {output_excel}")
else:
    print("❌ No tables found.")
