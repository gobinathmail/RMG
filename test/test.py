from selenium import webdriver
from selenium.webdriver.edge.service import Service as EdgeService
from selenium.webdriver.edge.options import Options as EdgeOptions
import time

# === CONFIGURATION ===
url = "https://oneproject.myatos.net/projects/66803/highlight"
output_path = r"C:\Script\rmg\test\page_dump.html"
driver_path = r"C:\Programs\edgedriver_win64\msedgedriver.exe"

# === SETUP EDGE DRIVER ===
options = EdgeOptions()
options.add_argument("--headless")
options.add_argument("--disable-gpu")
options.add_argument("--no-sandbox")

service = EdgeService(executable_path=driver_path)
driver = webdriver.Edge(service=service, options=options)

# === LOAD PAGE ===
driver.get(url)
time.sleep(10)  # Wait for JavaScript to load content

# === EXTRACT PAGE SOURCE ===
html = driver.page_source
driver.quit()

# === SAVE HTML TO FILE ===
with open(output_path, "w", encoding="utf-8") as f:
    f.write(html)

print(f"✅ HTML saved to {output_path}")
