# ===================================================
# ✅ Fairfield_step1_fixed.py
# Scrapes product Name, URL, SKU, Image from list pages
# ===================================================

import os
import time
import pandas as pd
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
from urllib.parse import urljoin, urlparse

# --- CONFIGURATION ---
BASE_DOMAIN = "https://fairfieldchair.com"

# ✅ FIX 1: Each entry is a string template with {} placeholder for page number
# ✅ FIX 2: Second URL had missing {} and truncated sortDirection=AS → ASC
BASE_URL_TEMPLATES = [
    "https://fairfieldchair.com/products/residential/shop-by-product/seating/desk-chairs?pageSize=96&page={}&sortKey=name&sortDirection=ASC",
    #"https://fairfieldchair.com/products/residential/shop-by-product/seating/motion-seating?pageSize=96&page={}&sortKey=name&sortDirection=ASC",
    #"https://fairfieldchair.com/products/residential/shop-by-product/seating/settees-chaises?pageSize=96&page={}&sortKey=name&sortDirection=ASC"
]

# ✅ FIX 3: Renamed from "Desks.xlsx" to match actual categories being scraped
OUTPUT_FILENAME = "Desk_Chairs.xlsx"

PAGE_WAIT = 25
CARD_IMG_TIMEOUT = 10
HEADLESS = True

# --- HELPERS ---
def get_category_name(url_template):
    """✅ FIX: Robustly extract last path segment as category name — works for any URL structure"""
    path = urlparse(url_template.replace("{}", "1")).path
    return path.rstrip("/").split("/")[-1]

def slow_scroll(driver, step=800, pause=0.3):
    """Scroll slowly to load lazy content"""
    last_height = driver.execute_script("return document.body.scrollHeight")
    y = 0
    while y < last_height:
        driver.execute_script(f"window.scrollTo(0, {y});")
        time.sleep(pause)
        y += step
        last_height = driver.execute_script("return document.body.scrollHeight")
    driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
    time.sleep(1)

def extract_img_url_from_card(driver, card_el, timeout=CARD_IMG_TIMEOUT):
    """Try to extract visible image URL from product card"""
    img_url = ""
    try:
        img = card_el.find_element(By.CSS_SELECTOR, "img.product-widget-image")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", img)
        time.sleep(0.15)
        end_time = time.time() + timeout
        while time.time() < end_time:
            src = (
                driver.execute_script(
                    "return arguments[0].currentSrc || arguments[0].src || ''", img
                )
                or ""
            ).strip()
            if not src:
                src = (img.get_attribute("src") or img.get_attribute("data-src") or "").strip()
            if not src:
                srcset = (img.get_attribute("srcset") or "").strip()
                if srcset:
                    src = srcset.split(",")[0].strip().split(" ")[0]
            natw = driver.execute_script("return arguments[0].naturalWidth || 0;", img)
            if src and not src.endswith(".svg") and int(natw) > 10:
                img_url = src
                break
            time.sleep(0.2)
    except Exception:
        pass
    if img_url and img_url.startswith("/"):
        img_url = urljoin(BASE_DOMAIN, img_url)
    return img_url or "N/A"

# --- MAIN SCRAPER ---
def scrape_with_selenium():
    all_products = []
    seen = set()

    options = webdriver.ChromeOptions()
    if HEADLESS:
        options.add_argument("--headless=new")
    options.add_argument("--window-size=1920,1080")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--lang=en-US")
    options.add_argument(
        "--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )

    driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)

    try:
        # ✅ FIX 1: Iterate over each URL template separately
        for template in BASE_URL_TEMPLATES:
            page_number = 1
            category_name = get_category_name(template)  # ✅ FIX: works for any URL path
            print(f"\n{'='*60}")
            print(f"Starting category: {category_name}")
            print(f"{'='*60}")

            while True:
                url = template.format(page_number)
                print(f"\n--- Scraping Page {page_number} --- → {url}")
                driver.get(url)

                try:
                    WebDriverWait(driver, PAGE_WAIT).until(
                        EC.presence_of_all_elements_located((By.CSS_SELECTOR, "div.product-widget, div.product-card"))
                    )
                except Exception:
                    print("✅ No more products found. Moving to next category.")
                    break

                slow_scroll(driver)
                time.sleep(2)  # extra pause to ensure lazy images

                soup = BeautifulSoup(driver.page_source, "html.parser")
                products = soup.find_all("div", class_="product-widget") + soup.find_all("div", class_="product-card")

                if not products:
                    print("⚠️ No products found on this page. Ending category.")
                    break

                card_els = driver.find_elements(By.CSS_SELECTOR, "div.product-widget, div.product-card")
                print(f"🔹 Found {len(products)} product cards")

                new_products_count = 0

                for i in range(min(len(products), len(card_els))):
                    try:
                        product = products[i]
                        card_el = card_els[i]

                        a_tag = product.find("a", href=True)
                        product_url = urljoin(BASE_DOMAIN, a_tag["href"]) if a_tag else "N/A"

                        name_tag = product.find("h4", class_="product-title")
                        if not name_tag:
                            name_tag = product.find("h3", class_="product-title")
                        product_name = name_tag.get_text(strip=True) if name_tag else "N/A"

                        sku_tag = product.find("h5", class_="product-sku")
                        if not sku_tag:
                            sku_tag = product.find("span", class_="sku")
                        sku = sku_tag.get_text(strip=True) if sku_tag else "N/A"

                        image_url = extract_img_url_from_card(driver, card_el, timeout=CARD_IMG_TIMEOUT)

                        key = f"{sku}|{product_url}"
                        if key in seen:
                            continue
                        seen.add(key)

                        all_products.append({
                            "Source": product_url,
                            "Image Url": image_url,
                            "Product Name": product_name,
                            "SKU": sku,
                        })
                        new_products_count += 1
                    except Exception as e:
                        print("❌ Error reading product:", e)

                print(f"✅ Added {new_products_count} new products (Total: {len(all_products)})")

                if new_products_count == 0:
                    print("⚠️ No new products on this page. Ending pagination.")
                    break

                page_number += 1
                time.sleep(1)

    finally:
        driver.quit()

    # --- SAVE ---
    if all_products:
        df = pd.DataFrame(all_products)
        if df["SKU"].str.strip().ne("").any():
            df = df.drop_duplicates(subset=["SKU"])
        else:
            df = df.drop_duplicates(subset=["Source"])

        df.reset_index(drop=True, inplace=True)
        df.to_excel(OUTPUT_FILENAME, index=False)

        print(f"\n✅ Saved {len(df)} products → {OUTPUT_FILENAME}")
        print(df.head(10).to_string(index=False))
    else:
        print("\n⚠️ No data collected.")

# --- RUN ---
if __name__ == "__main__":
    scrape_with_selenium()