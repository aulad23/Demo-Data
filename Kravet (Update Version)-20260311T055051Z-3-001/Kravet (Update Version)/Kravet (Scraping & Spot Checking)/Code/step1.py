import time
import math
import os
import pandas as pd

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# ========= Config =========
OUTPUT_XLSX = "kravet_Floor_Lamps_step1.xlsx"
SOURCE_URLS = [
    "https://www.kravet.com/lighting?product_type=Floor%20Lamps",
   
]
SLOW_SCROLL_STEP_PX = 500
SLOW_SCROLL_PAUSE_SEC = 0.8
BOTTOM_EXTRA_PASSES = 4
WAIT_TIMEOUT = 25
# ==========================


def build_driver():
    """
    Uses Selenium Manager to auto-detect Chrome & fetch the correct ChromeDriver.
    """
    options = webdriver.ChromeOptions()
    # options.add_argument("--headless=new")
    options.add_argument("--start-maximized")
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    # a real UA can help with anti-bot scripts
    options.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
    )
    return webdriver.Chrome(options=options)


def accept_cookies_if_any(driver):
    """
    Try to accept Cookie/Consent banners so results can render.
    """
    try:
        # Common Cookiebot button
        btns = driver.find_elements(By.CSS_SELECTOR, "button#CybotCookiebotDialogBodyLevelButtonLevelOptinAllowAll")
        if not btns:
            btns = driver.find_elements(By.CSS_SELECTOR, "button[class*='accept'], button[mode='primary'], .cookie-accept")
        for b in btns:
            if b.is_displayed():
                b.click()
                time.sleep(1)
                break
    except Exception:
        pass


def wait_for_list_items(driver, timeout=WAIT_TIMEOUT):
    """
    Wait until at least one product tile is present.
    """
    item_selectors = [
        "ol.ais-Hits-list li.ais-Hits-item",
        "ol.ais-InfiniteHits-list li.ais-InfiniteHits-item",
        "li.product-item",
        "div.product-item",
        "ol.products.list.items.product-items li.product-item",
    ]
    end = time.time() + timeout
    while time.time() < end:
        for sel in item_selectors:
            try:
                if driver.find_elements(By.CSS_SELECTOR, sel):
                    return True
            except Exception:
                pass
        time.sleep(0.5)
    return False


def slow_scroll_to_bottom(driver, step=SLOW_SCROLL_STEP_PX, pause=SLOW_SCROLL_PAUSE_SEC, extra_passes=BOTTOM_EXTRA_PASSES):
    last_height = driver.execute_script("return document.body.scrollHeight")
    curr_y = 0
    while True:
        curr_y += step
        driver.execute_script(f"window.scrollTo(0, {curr_y});")
        time.sleep(pause)
        new_height = driver.execute_script("return document.body.scrollHeight")
        if curr_y + 50 >= new_height:
            break
        if new_height > last_height:
            last_height = new_height
    for _ in range(extra_passes):
        driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
        time.sleep(max(0.9, pause))


def get_attr_safe(el, attr):
    try:
        return (el.get_attribute(attr) or "").strip()
    except Exception:
        return ""


def text_safe(el):
    try:
        return el.text.strip()
    except Exception:
        return ""


def debug_count_items(driver):
    candidates = [
        "ol.ais-Hits-list li.ais-Hits-item",
        "ol.ais-InfiniteHits-list li.ais-InfiniteHits-item",
        "li.product-item",
        "div.product-item",
        "ol.products.list.items.product-items li.product-item",
    ]
    for sel in candidates:
        try:
            cnt = len(driver.find_elements(By.CSS_SELECTOR, sel))
            print(f"   • {sel} -> {cnt}")
        except Exception:
            print(f"   • {sel} -> error")


def extract_items_from_page(driver, page_url):
    item_selectors = [
        "ol.ais-Hits-list li.ais-Hits-item",
        "ol.ais-InfiniteHits-list li.ais-InfiniteHits-item",
        "li.product-item",
        "div.product-item",
        "ol.products.list.items.product-items li.product-item",
    ]

    items = []
    for sel in item_selectors:
        els = driver.find_elements(By.CSS_SELECTOR, sel)
        if els:
            items = els
            break

    rows = []
    for item in items:
        try:
            # Link
            product_url = ""
            for a_sel in ["a.product-item-link", "a.result", "a"]:
                try:
                    a = item.find_element(By.CSS_SELECTOR, a_sel)
                    href = get_attr_safe(a, "href")
                    if href.startswith("http"):
                        product_url = href
                        break
                except Exception:
                    continue

            # Name
            name = ""
            for ns in [
                "strong.product.name.product-item-name a",
                "strong.product.name.product-item-name",
                ".product.name.product-item-name a",
                ".product.name.product-item-name",
                ".product-item-name a",
                ".product-item-name",
                ".product-name a",
                ".product-name",
                "a.product-item-link",
            ]:
                try:
                    el = item.find_element(By.CSS_SELECTOR, ns)
                    txt = text_safe(el)
                    if txt:
                        name = txt
                        break
                except Exception:
                    continue

            # SKU (sometimes absent on listing)
            sku = ""
            for ss in ["span.product-item-sku", ".product-item-sku", "span.sku", "[data-sku]"]:
                try:
                    el = item.find_element(By.CSS_SELECTOR, ss)
                    txt = text_safe(el) or get_attr_safe(el, "data-sku")
                    if txt:
                        sku = txt
                        break
                except Exception:
                    continue

            # Image
            img_url = ""
            try:
                img = item.find_element(By.CSS_SELECTOR, "img")
                for attr in ["src", "data-src", "data-original", "data-lazy", "data-ll-src"]:
                    val = get_attr_safe(img, attr)
                    if val and (val.startswith("http") or val.startswith("//")):
                        img_url = ("https:" + val) if val.startswith("//") else val
                        break
            except Exception:
                pass

            if product_url and name:
                rows.append(
                    {
                        "Product URL": product_url,
                        "Image URL": img_url,
                        "Product Name": name,
                        "SKU": sku,
                        "Page URL": page_url,
                    }
                )
        except Exception:
            continue
    return rows


def main():
    driver = None
    all_rows = []
    try:
        driver = build_driver()

        for url in SOURCE_URLS:
            print(f"\n🔎 Visiting: {url}")
            driver.get(url)
            time.sleep(1.5)

            accept_cookies_if_any(driver)

            if not wait_for_list_items(driver, timeout=WAIT_TIMEOUT):
                print("⚠️ No product tiles detected after waiting. Selector counts:")
                debug_count_items(driver)
            else:
                print("✅ Product list detected. Scrolling…")

            time.sleep(1.2)
            slow_scroll_to_bottom(driver)

            # tiny nudge
            driver.execute_script("window.scrollBy(0, 200);")
            time.sleep(1.0)

            print("🔎 Item counts by selector (post-scroll):")
            debug_count_items(driver)

            page_rows = extract_items_from_page(driver, url)
            print(f"✅ Collected {len(page_rows)} items from: {url}")
            all_rows.extend(page_rows)

        # De-duplicate
        seen = set()
        deduped = []
        for r in all_rows:
            pu = r.get("Product URL", "")
            if pu and pu not in seen:
                seen.add(pu)
                deduped.append(r)

        if deduped:
            df = pd.DataFrame(
                deduped, columns=["Product URL", "Image URL", "Product Name", "SKU", "Page URL"]
            )
        else:
            df = pd.DataFrame(columns=["Product URL", "Image URL", "Product Name", "SKU", "Page URL"])

        df.to_excel(OUTPUT_XLSX, index=False)
        print(f"\n💾 Saved {len(deduped)} items to {OUTPUT_XLSX}")

    finally:
        try:
            if driver:
                driver.quit()
        except Exception:
            pass


if __name__ == "__main__":
    main()
