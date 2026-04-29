from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
import pandas as pd
import time
import os

# ---------- Script Folder Path ----------
script_dir = os.path.dirname(os.path.abspath(__file__))

# ---------- Setup Chrome ----------
options = Options()
options.add_argument("--headless=new")  # comment out to see browser
options.add_argument("--disable-blink-features=AutomationControlled")
driver = webdriver.Chrome(options=options)

# ---------- Base URL ----------
domain = "https://www.curreyandcompany.com"
base_url = "https://www.curreyandcompany.com/c/lighting/flush-mounts/?"

all_data = []
page = 1

while True:
    # Build page URL
    if "?" in base_url and not base_url.endswith("?"):
        page_url = base_url + f"&page={page}"
    else:
        page_url = base_url + f"page={page}"

    print(f"\n🔎 Scraping page {page}: {page_url}")
    driver.get(page_url)
    time.sleep(4)  # wait for JS

    product_blocks = driver.find_elements(By.CSS_SELECTOR, "div.relative.group")
    product_count = len(product_blocks)

    # যদি কোন প্রোডাক্ট না পায়, তাহলে লুপ থামাও
    if product_count == 0:
        print(f"⚠️ No products found on page {page}. Stopping scraping.")
        break

    for p in product_blocks:
        try:
            # Product URL
            a_tag = p.find_element(By.CSS_SELECTOR, "a[href]")
            product_url = a_tag.get_attribute("href")
            if not product_url.startswith("http"):
                product_url = domain + product_url

            # Image URL
            img_tag = p.find_element(By.CSS_SELECTOR, "img")
            img_src = img_tag.get_attribute("src")
            image_url = img_src if img_src.startswith("http") else domain + img_src

            # Product Name
            name_tag = p.find_element(By.CSS_SELECTOR, "div.paragraph-3a-sm-desktop")
            product_name = name_tag.text.strip()

            # SKU
            sku_tag = p.find_element(By.CSS_SELECTOR, "div.paragraph-3b-sm")
            sku = sku_tag.text.strip()

            all_data.append({
                "Product URL": product_url,
                "Image URL": image_url,
                "Product Name": product_name,
                "SKU": sku
            })
        except Exception as e:
            print(f"⚠️ Error reading product: {e}")
            continue

    print(f"✅ Page {page} scraped, {product_count} products found.")
    page += 1
    time.sleep(2)

driver.quit()

# ---------- Save Data (Same folder as this script) ----------
product_file = os.path.join(script_dir, "currey_Flush_Mount.xlsx")

if all_data:
    df = pd.DataFrame(all_data)
    df.to_excel(product_file, index=False)
    print(f"\n💾 All product data saved: {product_file}")
else:
    print("\n❌ No product data scraped.")
