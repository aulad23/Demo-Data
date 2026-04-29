# -*- coding: utf-8 -*-
# century_scraper_full_v11_updated.py
# Full scraper with ALL description fields extracted
# UPDATED v11: Client Feedback Changes
#   - "Product URL" → "Source"
#   - "List Price" → "Price"
#   - Added "Manufacturer" column (value: "Century")
#   - Image URL now scraped from product detail page (first product image src, base URL only)
#   - Price & MSRP: numeric only (no $ or USD)

import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import NoSuchElementException, TimeoutException
import time
import re

# ================= CONFIG =================
INPUT_FILE = "century_Dressers_Chests.xlsx"
OUTPUT_FILE = "century_Dressers_Chests_final.xlsx"
MANUFACTURER = "Century"
# ==========================================

# All known key-value fields found in description div
DESCRIPTION_FIELD_MAP = {
    "Finish":               "Finish",
    "Fabric":               "Fabric",
    "Leather":              "Leather",
    "Seat Cushion Type":    "Seat Cushion Type",
    "Back Cushion Style":   "Back Cushion Style",
    "Back Cushion Type":    "Back Cushion Type",
    "Back Cushion Height":  "Back Cushion Height",
    "Back Rail Height":     "Back Rail Height",
    "Base":                 "Base",
    "Base Treatment":       "Base Treatment",
    "Edge Option":          "Edge Option",
    "Seat Cushion Fill":    "Seat Cushion Fill",
    "Back Cushion Fill":    "Back Cushion Fill",
}


# Selenium driver
def create_driver():
    options = Options()
    options.headless = True
    options.add_argument("--disable-gpu")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    driver = webdriver.Chrome(options=options)
    driver.set_page_load_timeout(30)
    return driver


# ──────────────────────────────────────────
# Extract Image URL from product detail page
# Gets the first product image src (base URL without width params)
# ──────────────────────────────────────────
def extract_image_url(driver):
    image_url = ""
    try:
        # Try to find the first product image in the media gallery
        img_elem = driver.find_element(
            By.CSS_SELECTOR,
            "div.product__media-gallery img, "
            "div.product__media img, "
            "li.product__media-item img"
        )
        src = img_elem.get_attribute("src") or ""
        if src:
            # Clean the URL: remove query parameters (?v=...&width=...)
            # e.g. //shop.centuryfurniture.com/cdn/shop/files/C6C-221_SILO_FM2018.jpg?v=1773802823&width=1946
            # → shop.centuryfurniture.com/cdn/shop/files/C6C-221_SILO_FM2018.jpg
            clean_url = src.split("?")[0]          # remove query string
            clean_url = clean_url.lstrip("/")      # remove leading //
            image_url = clean_url
    except NoSuchElementException:
        pass
    except Exception as e:
        print(f"Error extracting Image URL: {e}")
    return image_url


# ──────────────────────────────────────────
# Extract dimensions + Seat + Arm from accordion
# ──────────────────────────────────────────
def extract_dimensions_from_accordion(driver):
    dims = {
        "Width": "", "Depth": "", "Diameter": "", "Height": "",
        "Weight": "", "Seat": "", "Arm": ""
    }
    summary_elem = None
    try:
        summary_elem = driver.find_element(
            By.XPATH, "//summary[.//h2[contains(text(),'Dimensions')]]"
        )
        driver.execute_script("arguments[0].click();", summary_elem)
        time.sleep(0.5)

        content_div = summary_elem.find_element(
            By.XPATH, "./following-sibling::div[contains(@class,'accordion__content')]"
        )
        html = content_div.get_attribute("innerHTML")
        lines = re.split(r'<p>|</p>', html, flags=re.IGNORECASE)

        for line in lines:
            clean_line = re.sub(r'<.*?>', '', line).strip()
            if not clean_line:
                continue

            if m := re.search(r'(?:WEIGHT|OVERALL WEIGHT):?\s*([\d\.]+)', clean_line, re.IGNORECASE):
                dims["Weight"] = m.group(1)
            if m := re.search(r'(?:HEIGHT|OVERALL HEIGHT):?\s*([\d\.]+)', clean_line, re.IGNORECASE):
                dims["Height"] = m.group(1)
            if m := re.search(r'(?:WIDTH|OVERALL WIDTH):?\s*([\d\.]+)', clean_line, re.IGNORECASE):
                dims["Width"] = m.group(1)
            if m := re.search(r'(?:DEPTH|OVERALL DEPTH):?\s*([\d\.]+)', clean_line, re.IGNORECASE):
                dims["Depth"] = m.group(1)
            if m := re.search(r'DIAMETER:?\s*([\d\.]+)', clean_line, re.IGNORECASE):
                dims["Diameter"] = m.group(1)
            if m := re.search(r'Seat Height:?\s*([\d\.]+)', clean_line, re.IGNORECASE):
                dims["Seat"] = m.group(1)
            if m := re.search(r'Arm Height:?\s*([\d\.]+)', clean_line, re.IGNORECASE):
                dims["Arm"] = m.group(1)
    except NoSuchElementException:
        pass
    except Exception as e:
        print(f"Error extracting dimensions: {e}")
    return dims, summary_elem


# ──────────────────────────────────────────
# Clean description extractor
# ──────────────────────────────────────────
def extract_clean_description(div_element):
    if not div_element:
        return ""
    try:
        html = div_element.get_attribute("innerHTML")
        parts = re.split(r'<br\s*/?>|</p>', html, flags=re.IGNORECASE)
        clean_lines = []
        for line in parts:
            text = re.sub(r'<.*?>', '', line).strip()
            if not text:
                continue
            if re.search(r'OVERALL\s+(HEIGHT|WIDTH|DEPTH)|HEIGHT|WIDTH|DEPTH|WEIGHT|DIAMETER', text, re.IGNORECASE):
                continue
            clean_lines.append(text)
        return " ".join(clean_lines)
    except Exception as e:
        print(f"Error extracting description: {e}")
        return ""


# ──────────────────────────────────────────
# GENERIC: Extract all key-value fields from description div
# ──────────────────────────────────────────
def extract_description_fields(div_element):
    """Extract all known key:value pairs from the product description div."""
    results = {col: "" for col in DESCRIPTION_FIELD_MAP.values()}

    if not div_element:
        return results

    try:
        html = div_element.get_attribute("innerHTML")
        lines = re.split(r'<br\s*/?>|</?p\s*/?>', html, flags=re.IGNORECASE)

        for line in lines:
            clean = re.sub(r'<.*?>', '', line).strip()
            if not clean:
                continue

            for site_label, col_name in DESCRIPTION_FIELD_MAP.items():
                pattern = re.escape(site_label) + r'\s*:\s*(.+)'
                match = re.search(pattern, clean, re.IGNORECASE)
                if match:
                    value = match.group(1).strip()
                    if not results[col_name]:
                        results[col_name] = value

    except Exception as e:
        print(f"Error extracting description fields: {e}")

    return results


# ──────────────────────────────────────────
# Extract COM from Dimensions accordion
# ──────────────────────────────────────────
def extract_com(summary_elem):
    com = ""
    if not summary_elem:
        return com
    try:
        p_elements = summary_elem.find_elements(
            By.XPATH, "./following-sibling::div[contains(@class,'accordion__content')]//p"
        )
        for p in p_elements:
            text = p.text.strip()
            match = re.search(r'(?:COM|COM Fabric).*?([\d\.]+\s*\w+)', text, re.IGNORECASE)
            if match:
                com = match.group(1)
                break
    except Exception as e:
        print(f"Error extracting COM: {e}")
    return com


# ──────────────────────────────────────────
# Helper: strip $ and USD from price string
# "$3,297 USD" → "3,297"   |   "$1,500.00" → "1,500.00"
# ──────────────────────────────────────────
def clean_price_string(raw):
    """Remove dollar sign, 'USD' text, and extra whitespace from a price string."""
    if not raw:
        return ""
    cleaned = raw.replace("$", "").strip()
    cleaned = re.sub(r'\s*USD\s*', '', cleaned, flags=re.IGNORECASE).strip()
    return cleaned


# ──────────────────────────────────────────
# Extract Price (was List Price, now just "Price")
# Output: numeric only, e.g. "3,297"
# ──────────────────────────────────────────
def extract_price(driver):
    price = ""
    try:
        price_elem = driver.find_element(By.CSS_SELECTOR, "div.price.price--large")
        html_text = price_elem.get_attribute("innerText").strip()
        clean_text = re.sub(r'MSRP\s*\$?\s*[\d,]+', '', html_text, flags=re.IGNORECASE)
        match = re.search(r'\$\s*[\d,]+(?:\.\d+)?\s*(?:USD)?', clean_text)
        if match:
            price = clean_price_string(match.group(0))
        else:
            price = clean_price_string(clean_text)
    except Exception as e:
        print(f"Error extracting Price: {e}")
    return price


# ──────────────────────────────────────────
# Extract MSRP separately
# Output: numeric only, e.g. "4,125"
# ──────────────────────────────────────────
def extract_msrp(driver):
    msrp = ""
    try:
        price_elem = driver.find_element(By.CSS_SELECTOR, "div.price.price--large")
        html_text = price_elem.get_attribute("innerText").strip()
        match = re.search(r'MSRP\s*\$?\s*([\d,]+)', html_text, flags=re.IGNORECASE)
        if match:
            msrp = match.group(1).strip()
    except Exception as e:
        print(f"Error extracting MSRP: {e}")
    return msrp


# ──────────────────────────────────────────
# Extract Materials from accordion
# ──────────────────────────────────────────
def extract_materials(driver):
    materials = ""
    try:
        summary_elem = driver.find_element(
            By.XPATH, "//summary[.//h2[contains(text(),'Materials')]]"
        )
        driver.execute_script("arguments[0].click();", summary_elem)
        time.sleep(0.5)

        content_div = summary_elem.find_element(
            By.XPATH, "./following-sibling::div[contains(@class,'accordion__content')]"
        )
        html = content_div.get_attribute("innerHTML")
        lines = re.split(r'<p>|</p>|<br\s*/?>', html, flags=re.IGNORECASE)
        clean_parts = []
        for line in lines:
            text = re.sub(r'<.*?>', '', line).strip()
            if text:
                clean_parts.append(text)
        materials = " | ".join(clean_parts)
    except NoSuchElementException:
        pass
    except Exception as e:
        print(f"Error extracting Materials: {e}")
    return materials


# ──────────────────────────────────────────
# Extract WARNING (Prop 65) text
# ──────────────────────────────────────────
def extract_warning(driver):
    warning = ""
    try:
        # Method 1: P65 warning image anchor
        try:
            img_elem = driver.find_element(
                By.XPATH,
                "//img[contains(@src,'p65warnings') or contains(@src,'warning.svg')]"
            )
            parent = img_elem.find_element(By.XPATH, "./..")
            text = parent.text.strip()
            if text and "WARNING" in text.upper() and len(text) > 20:
                warning = text
            else:
                grandparent = parent.find_element(By.XPATH, "./..")
                text = grandparent.text.strip()
                if text and "WARNING" in text.upper():
                    warning = text
        except NoSuchElementException:
            pass

        # Method 2: XPath with "." for descendant text
        if not warning:
            try:
                elems = driver.find_elements(
                    By.XPATH,
                    "//*[contains(.,'WARNING') and "
                    "(contains(.,'P65') or contains(.,'chemicals') or contains(.,'cancer'))]"
                )
                best = ""
                for elem in elems:
                    text = elem.text.strip()
                    if 10 < len(text) < 500 and "WARNING" in text.upper():
                        if not best or len(text) < len(best):
                            best = text
                if best:
                    warning = best
            except Exception:
                pass

        # Method 3: CSS class selectors
        if not warning:
            selectors = [
                "div.p65-warning", "div[class*='p65']",
                "div[class*='warning']", "p[class*='warning']",
            ]
            for sel in selectors:
                try:
                    elem = driver.find_element(By.CSS_SELECTOR, sel)
                    text = elem.text.strip()
                    if text and "WARNING" in text.upper():
                        warning = text
                        break
                except NoSuchElementException:
                    continue

        # Method 4: Regex on page source
        if not warning:
            try:
                page_source = driver.page_source
                match = re.search(
                    r'WARNING[:\s]*This product can expose you to chemicals'
                    r'.*?(?:www\.P65Warnings\.ca\.gov\S*)',
                    page_source, re.IGNORECASE | re.DOTALL
                )
                if match:
                    raw = match.group(0)
                    warning = re.sub(r'<.*?>', '', raw).strip()
            except Exception:
                pass

    except Exception as e:
        print(f"Error extracting WARNING: {e}")
    return warning


# ──────────────────────────────────────────
# Extract Shipping & Returns from accordion
# ──────────────────────────────────────────
def extract_shipping_returns(driver):
    shipping = ""
    try:
        summary_elem = driver.find_element(
            By.XPATH, "//summary[.//h2[contains(text(),'Shipping') or contains(text(),'Returns')]]"
        )
        driver.execute_script("arguments[0].click();", summary_elem)
        time.sleep(0.5)

        content_div = summary_elem.find_element(
            By.XPATH, "./following-sibling::div[contains(@class,'accordion__content')]"
        )
        html = content_div.get_attribute("innerHTML")
        lines = re.split(r'<p>|</p>|<br\s*/?>', html, flags=re.IGNORECASE)
        clean_parts = []
        for line in lines:
            text = re.sub(r'<.*?>', '', line).strip()
            if text:
                clean_parts.append(text)
        shipping = " ".join(clean_parts)
    except NoSuchElementException:
        pass
    except Exception as e:
        print(f"Error extracting Shipping & Returns: {e}")
    return shipping


# ──────────────────────────────────────────
# Extract Stock Status
# ──────────────────────────────────────────
def extract_stock_status(driver):
    stock = ""
    try:
        selectors = [
            "span.product__inventory", "div.product__inventory",
            "p.product__inventory", "[class*='inventory']",
            "[class*='stock']", "[class*='availability']",
        ]
        for sel in selectors:
            try:
                elem = driver.find_element(By.CSS_SELECTOR, sel)
                text = elem.text.strip()
                if text:
                    stock = text
                    break
            except NoSuchElementException:
                continue

        if not stock:
            try:
                form_area = driver.find_element(
                    By.CSS_SELECTOR,
                    "div.product__info-wrapper, div.product-form, form[action*='cart']"
                )
                html = form_area.get_attribute("innerHTML")
                match = re.search(r'<strong>\s*(In stock[^<]*)</strong>', html, re.IGNORECASE)
                if match:
                    stock = match.group(1).strip()
                else:
                    match = re.search(r'(In stock[^<.]*\.?\s*Ships[^<.]*\.?)', html, re.IGNORECASE)
                    if match:
                        stock = re.sub(r'<.*?>', '', match.group(0)).strip()
            except Exception:
                pass

        if not stock:
            try:
                sold_btn = driver.find_element(
                    By.XPATH, "//button[contains(text(),'Sold out') or contains(text(),'sold out')]"
                )
                if sold_btn:
                    stock = "Sold out"
            except NoSuchElementException:
                pass

        if not stock:
            try:
                body_text = driver.find_element(By.TAG_NAME, "body").text
                match = re.search(r'(In stock\.?\s*Ships[^\n]*)', body_text, re.IGNORECASE)
                if match:
                    stock = match.group(1).strip()
                elif "sold out" in body_text.lower():
                    stock = "Sold out"
            except Exception:
                pass

    except Exception as e:
        print(f"Error extracting Stock Status: {e}")
    return stock


# ──────────────────────────────────────────
# Product Family Id from Product Name
# ──────────────────────────────────────────
def get_product_family_id(product_name):
    if not product_name:
        return ""
    family = re.split(r'\s*[-,./]\s*', product_name, maxsplit=1)[0].strip()
    return family


# ================== MAIN ===================
def main():
    df_links = pd.read_excel(INPUT_FILE)
    driver = create_driver()
    final_data = []

    for idx, row in df_links.iterrows():
        product_link = row.get('Product URL', '')
        if not product_link:
            continue

        print(f"\n🔎 Scraping: {product_link}")
        try:
            driver.get(product_link)
            WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.TAG_NAME, "body"))
            )
            time.sleep(1)
        except TimeoutException:
            print("❌ Page did not load in time.")
            continue

        # ── SKU ──
        try:
            sku_elem = driver.find_element(By.CSS_SELECTOR, "div.hideAll span.sku")
            sku = sku_elem.text.strip()
        except NoSuchElementException:
            sku = ""

        # ── Image URL from detail page ──
        image_url = extract_image_url(driver)

        # ── Description div → Description text + all key-value fields ──
        desc_div = None
        description = ""
        desc_fields = {col: "" for col in DESCRIPTION_FIELD_MAP.values()}
        try:
            desc_div = driver.find_element(
                By.CSS_SELECTOR, "div.product__description.rte.quick-add-hidden"
            )
            description = extract_clean_description(desc_div)
            desc_fields = extract_description_fields(desc_div)
        except NoSuchElementException:
            pass

        # ── Dimensions (includes Seat, Arm) ──
        dims, summary_elem = extract_dimensions_from_accordion(driver)
        if not any(dims.values()):
            dims = {
                "Width": "", "Depth": "", "Diameter": "",
                "Height": "", "Weight": "", "Seat": "", "Arm": ""
            }

        # ── COM ──
        com = extract_com(summary_elem)

        # ── Price (was List Price) ──
        price = extract_price(driver)

        # ── MSRP ──
        msrp = extract_msrp(driver)

        # ── Materials ──
        materials = extract_materials(driver)

        # ── WARNING (Prop 65) ──
        warning = extract_warning(driver)

        # ── Shipping & Returns ──
        shipping = extract_shipping_returns(driver)

        # ── In Stock status ──
        stock_status = extract_stock_status(driver)

        # ── Product Family Id ──
        product_name = row.get('Product Name', '')
        product_family_id = get_product_family_id(product_name)

        # ── Build product data dict ──
        product_data = {
            "Manufacturer": MANUFACTURER,              # always "Century" — first column
            "Source": product_link,                    # was "Product URL"
            "Image URL": image_url,                    # now scraped from detail page
            "Product Name": product_name,
            "Product Family Id": product_family_id,
            "SKU": sku,
            "Description": description,
            "Price": price,                            # was "List Price"
            "MSRP": msrp,
            "Weight": dims["Weight"],
            "Width": dims["Width"],
            "Depth": dims["Depth"],
            "Diameter": dims["Diameter"],
            "Height": dims["Height"],
            "Com": com,
            # -- All description key-value fields --
            "Finish": desc_fields.get("Finish", ""),
            "Fabric": desc_fields.get("Fabric", ""),
            "Leather": desc_fields.get("Leather", ""),
            "Seat Cushion Type": desc_fields.get("Seat Cushion Type", ""),
            "Back Cushion Style": desc_fields.get("Back Cushion Style", ""),
            "Back Cushion Type": desc_fields.get("Back Cushion Type", ""),
            "Back Cushion Height": desc_fields.get("Back Cushion Height", ""),
            "Back Rail Height": desc_fields.get("Back Rail Height", ""),
            "Base": desc_fields.get("Base", ""),
            "Base Treatment": desc_fields.get("Base Treatment", ""),
            "Edge Option": desc_fields.get("Edge Option", ""),
            "Seat Cushion Fill": desc_fields.get("Seat Cushion Fill", ""),
            "Back Cushion Fill": desc_fields.get("Back Cushion Fill", ""),
            # -- Dimensions-based fields --
            "Seat Height": dims["Seat"],
            "Arm Height": dims["Arm"],
            # -- Other sections --
            "Materials": materials,
            "Warning": warning,
            "Shipping & Returns": shipping,
            "In Stock": stock_status,
        }

        final_data.append(product_data)

        print(f"✅ {product_name} | FamilyId:{product_family_id} | Price:{price} | MSRP:{msrp} | SKU:{sku} | "
              f"H:{dims['Height']} W:{dims['Width']} D:{dims['Depth']} Weight:{dims['Weight']} "
              f"Dia:{dims['Diameter']} | COM:{com} Seat:{dims['Seat']} Arm:{dims['Arm']} | "
              f"Finish:{desc_fields.get('Finish','')} | Fabric:{desc_fields.get('Fabric','')} | "
              f"Leather:{desc_fields.get('Leather','')} | Base:{desc_fields.get('Base','')} | "
              f"SeatFill:{desc_fields.get('Seat Cushion Fill','')} | BackFill:{desc_fields.get('Back Cushion Fill','')} | "
              f"ImageURL:{image_url[:60]}... | "
              f"Materials:{materials[:40]}... | Warning:{'Yes' if warning else 'No'} | Stock:{stock_status}")

    driver.quit()

    # Save to Excel
    df_final = pd.DataFrame(final_data)
    df_final.to_excel(OUTPUT_FILE, index=False)
    print(f"\n✅ Scraping complete. File saved to: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()