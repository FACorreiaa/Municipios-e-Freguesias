from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options
from bs4 import BeautifulSoup
import pandas as pd
import time
import re

# Set up Chrome options to mimic a real browser
chrome_options = Options()
chrome_options.add_argument("--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36")
chrome_options.add_argument("--disable-blink-features=AutomationControlled")
chrome_options.add_experimental_option("excludeSwitches", ["enable-automation"])
chrome_options.add_experimental_option('useAutomationExtension', False)

# Initialize the driver (ensure chromedriver is installed and in PATH)
driver = webdriver.Chrome(options=chrome_options)
driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")

# Base URL
url = "https://appls.portalautarquico.pt/Info_Autarquias/Freguesias_List.aspx"

driver.get(url)
page = 1
all_data = []  # List to hold all rows as dicts
max_pages = 200  # Safety limit; ~62 pages for 3091 items

while page <= max_pages:
    print(f"Processing page {page}...")

    # Parse current page
    soup = BeautifulSoup(driver.page_source, 'html.parser')
    table = soup.find('table', id='wt9_wtMainContent_wtSIGEMoradasTodosFregLCTable')
    
    if table:
        rows = table.find('tbody').find_all('tr')
        for row in rows:
            cols = row.find_all('td')
            if len(cols) >= 10:  # Ensure full row
                row_data = {
                    'Distrito': cols[0].get_text(strip=True),
                    'Município': cols[1].get_text(strip=True),
                    'Freguesia': cols[2].get_text(strip=True),
                    'Rua': cols[3].get_text(strip=True),
                    'Localidade': cols[4].get_text(strip=True),
                    'Código Postal': cols[5].get_text(strip=True),
                    'Mapa': cols[6].find('a')['href'] if cols[6].find('a') else '',  # Extract map URL
                    'Email': cols[7].get_text(strip=True),
                    'Tel': cols[8].get_text(strip=True),
                    'Sítio': cols[9].find('a')['href'] if cols[9].find('a') else cols[9].get_text(strip=True)  # Prefer href, fallback to text
                }
                all_data.append(row_data)
        
        num_items = len(rows)
        print(f"Extracted {num_items} rows from page {page} (total so far: {len(all_data)})")
    else:
        print(f"No table found on page {page}")
        break

    if num_items == 0:
        print("No items found. Stopping.")
        break

    # Find and click the next button
    try:
        next_button = WebDriverWait(driver, 10).until(
            EC.element_to_be_clickable((By.XPATH, "//a[contains(@class, 'ListNavigation_Next') or contains(text(), 'próximo')]"))
        )
        # Check if disabled: get class and check for 'disabled'
        class_attr = next_button.get_attribute('class') or ''
        if 'disabled' in class_attr.lower():
            print("Next button disabled. End of pages.")
            break
        
        print("Clicking next...")
        driver.execute_script("arguments[0].click();", next_button)
        time.sleep(4)  # Wait for load
        page += 1
        
    except Exception as e:
        print(f"Could not click next: {e}. Stopping.")
        break

driver.quit()

# Save to Excel
if all_data:
    df = pd.DataFrame(all_data)
    df.to_excel('freguesias_completa.xlsx', index=False, engine='openpyxl')
    print(f"Scraping complete. Data saved to 'freguesias_completa.xlsx' with {len(all_data)} records.")
else:
    print("No data extracted.")