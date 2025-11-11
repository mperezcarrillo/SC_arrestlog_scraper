# Sarasota County Arrest Log Scraper with pagination
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
import pandas as pd
from datetime import datetime, timedelta
import time
import os

# ---------- Config ----------
MAIN_URL = "https://www.sarasotasheriff.org/arrest-reports/index.php"
EXCEL_FILE = "sarasota_arrests.xlsx"
options = Options()
# options.add_argument("--headless")  # Uncomment to run in background
driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
wait = WebDriverWait(driver, 15)

def find_date_input():
    """Find the date input in any iframe or nested iframe."""
    driver.switch_to.default_content()
    iframes = driver.find_elements(By.TAG_NAME, "iframe")
    for frame in iframes:
        driver.switch_to.frame(frame)
        try:
            return driver.find_element(By.ID, "date")
        except:
            try:
                return driver.find_element(By.NAME, "date")
            except:
                # Check nested iframes
                nested_frames = driver.find_elements(By.TAG_NAME, "iframe")
                for nested in nested_frames:
                    driver.switch_to.frame(nested)
                    try:
                        return driver.find_element(By.ID, "date")
                    except:
                        try:
                            return driver.find_element(By.NAME, "date")
                        except:
                            driver.switch_to.parent_frame()
        driver.switch_to.default_content()
    raise Exception("Could not find date input in any iframe")

all_data = []

try:
    for i in range(30):  # last 30 days
        date_obj = datetime.today() - timedelta(days=i)
        date_str = date_obj.strftime("%m/%d/%Y")  # MM/DD/YYYY

        driver.get(MAIN_URL)
        time.sleep(3)

        try:
            date_input = find_date_input()
        except Exception as e:
            print(f"Could not find date input for {date_str}: {e}")
            continue

        # Input the date
        date_input.click()
        date_input.clear()
        date_input.send_keys(date_str)

        # Click submit button
        try:
            submit_btn = driver.find_element(By.CSS_SELECTOR, "button[type='submit']")
            submit_btn.click()
        except Exception as e:
            print(f"Submit button not found for {date_str}: {e}")
            continue

        time.sleep(3)  # wait for results

        # ---------- Scrape table with pagination ----------
        try:
            while True:
                table_rows = driver.find_elements(By.CSS_SELECTOR, "table tr")
                if len(table_rows) <= 1:
                    print(f"No arrests found for {date_str}")
                    break

                for row in table_rows[1:]:
                    cells = row.find_elements(By.TAG_NAME, "td")
                    if len(cells) < 5:
                        continue
                    all_data.append({
                        "Arrest Date": cells[0].text,
                        "Arresting Agency": cells[1].text,
                        "Last Name": cells[2].text,
                        "First Name": cells[3].text,
                        "Charges": cells[4].text,
                        "Scrape Timestamp": datetime.utcnow()
                    })

                # Pagination: click 'Next' if exists and enabled
                try:
                    next_btn = driver.find_element(By.LINK_TEXT, "Next")
                    if "disabled" in next_btn.get_attribute("class"):
                        break
                    next_btn.click()
                    time.sleep(2)  # wait for next page
                except:
                    break

            print(f"✅ Collected arrests for {date_str}")
        except Exception as e:
            print(f"Error scraping table for {date_str}: {e}")

    # ---------- Save to Excel ----------
    if all_data:
        df_new = pd.DataFrame(all_data)
        if os.path.exists(EXCEL_FILE):
            df_existing = pd.read_excel(EXCEL_FILE)
            df_combined = pd.concat([df_existing, df_new], ignore_index=True)
            df_combined = df_combined.drop_duplicates(
                subset=["Arrest Date", "Arresting Agency", "Last Name", "First Name", "Charges"]
            )
        else:
            df_combined = df_new
        df_combined.to_excel(EXCEL_FILE, index=False)
        print(f"✅ Excel updated: {len(df_new)} new rows, total {len(df_combined)} rows")
    else:
        print("No new data found in the last 30 days.")

finally:
    driver.quit()
