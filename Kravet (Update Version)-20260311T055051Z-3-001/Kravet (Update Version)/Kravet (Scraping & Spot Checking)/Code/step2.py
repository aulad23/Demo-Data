import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager  # <— add

# Load the Step-1 Excel
df = pd.read_excel("kravet_Nightstands_step1.xlsx")

options = webdriver.ChromeOptions()
# If Chrome isn't found automatically, uncomment and set the path:
# options.binary_location = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
# options.add_argument("--headless=new")  # optional

# Use webdriver-manager to get the right driver
service = Service(ChromeDriverManager().install())
driver = webdriver.Chrome(service=service, options=options)

# Ensure output columns exist
for col in ["Details", "Description"]:
    if col not in df.columns:
        df[col] = ""

for index, row in df.iterrows():
    url = row.get("Product URL") or row.get("Product link")
    if not url or str(url).lower().startswith("nan"):
        continue

    try:
        driver.get(url)
        time.sleep(4)

        # --- DETAILS ---
        details_data = []
        try:
            detail_rows = driver.find_elements(
                By.CSS_SELECTOR,
                "#details table#product-attribute-specs-table tbody tr"
            )
            for tr in detail_rows:
                key = tr.find_element(By.CSS_SELECTOR, "th").text.strip()
                val = tr.find_element(By.CSS_SELECTOR, "td").text.strip()
                details_data.append(f"{key}: {val}")
        except Exception:
            pass
        df.at[index, "Details"] = ", ".join(details_data)

        # --- DESCRIPTION ---
        try:
            desc_el = driver.find_element(By.CSS_SELECTOR, "div.product-description-container")
            df.at[index, "Description"] = desc_el.text.strip()
        except Exception:
            df.at[index, "Description"] = ""

        print(f"✓ Row {index+1}: {row.get('Product Name','(no name)')}")

    except Exception as e:
        print(f"✗ Row {index+1} error: {e}")

out_path = "kravet_dressers_step2_details.xlsx"
df.to_excel(out_path, index=False)
print(f"✅ Saved results to {out_path}")

driver.quit()
