from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
import pandas as pd
import time
from pathlib import Path
import os
import re
import json

# ================== Paths ==================
INPUT_FILE  = "bernhardt_Fabric.xlsx"
OUTPUT_FILE = "bernhardt_Fabric_Final.xlsx"

# ================== Load Excel ==================
df = pd.read_excel(INPUT_FILE)

# All columns — Desk Chair + Fabric category combined
required_cols = [
    "Product URL", "Image URL", "Product Name", "SKU", "Product Family ID",
    "Description", "Weight", "Width", "Depth", "Diameter", "Height", "Finish",
    # Desk Chair specific
    "Seat Width", "Seat Depth", "Seat Height",
    "Arm Width", "Arm Depth", "Arm Height", "COM",
    # Fabric category specific
    "Fabric Grade", "Content Details", "Cleaning Code",
]

for col in required_cols:
    if col not in df.columns:
        df[col] = ""

df["Image URL"] = ""

# ================== Selenium Setup ==================
def make_driver(headless=True):
    opts = Options()
    if headless:
        opts.add_argument("--headless=new")
    opts.add_argument("--window-size=1920,1080")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 20.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
    driver = webdriver.Chrome(options=opts)
    driver.implicitly_wait(0.5)
    return driver

driver = make_driver(headless=False)
wait   = WebDriverWait(driver, 12)

# ================== Helpers ==================
PAT_W   = re.compile(r'W:\s*([\d.,]+(?:\s*(?:in|cm|mm))?)',       flags=re.I)
PAT_D   = re.compile(r'D:\s*([\d.,]+(?:\s*(?:in|cm|mm))?)',       flags=re.I)
PAT_H   = re.compile(r'H:\s*([\d.,]+(?:\s*(?:in|cm|mm))?)',       flags=re.I)
PAT_DIA = re.compile(r'Dia\.?:\s*([\d.,]+(?:\s*(?:in|cm|mm))?)',  flags=re.I)

def normalize_ws(s: str) -> str:
    if s is None:
        return ""
    s = s.replace("\xa0", " ").replace("&nbsp;", " ")
    return re.sub(r"[ \t]+", " ", s).strip()

def safe_match(pattern, text):
    m = pattern.search(text)
    if m:
        val = m.group(1).strip()
        if re.search(r"\d", val):
            return val[:23]
    return ""

def _first_in_value(elems):
    for el in elems:
        t = (el.text or "").strip()
        if " in" in t.lower():
            return t
    for el in elems:
        t = (el.text or "").strip()
        if re.search(r"\d", t):
            return t
    return ""

# ================== DIMENSIONS PANEL ==================
# Handles both Desk Chair (seat/arm dims) and Fabric (basic W/D/H/Dia only)
def scrape_dimensions_panel_all(driver, wait):
    results = {
        "Width": "", "Depth": "", "Height": "", "Diameter": "",
        "Seat Width": "", "Seat Depth": "", "Seat Height": "",
        "Arm Width": "", "Arm Depth": "", "Arm Height": "",
    }
    try:
        try:
            btn = driver.find_element(By.XPATH, "//panel[@panel-title='Dimensions']//button")
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
            driver.execute_script("arguments[0].click();", btn)
            time.sleep(0.3)
        except Exception:
            pass

        panel_body = wait.until(
            EC.presence_of_element_located((
                By.XPATH,
                "//panel[@panel-title='Dimensions']//div[contains(@class,'panel-body')]"
            ))
        )

        for ul in panel_body.find_elements(By.CSS_SELECTOR, "ul.no-bullets"):
            items = ul.find_elements(By.TAG_NAME, "li")
            if not items:
                continue
            label = (items[0].text or "").strip().upper()
            val   = normalize_ws(_first_in_value(items[1:]))
            if not val:
                continue

            if "SEAT WIDTH" in label:
                results["Seat Width"] = val
            elif "SEAT DEPTH" in label:
                results["Seat Depth"] = val
            elif "SEAT HEIGHT" in label:
                results["Seat Height"] = val
            elif "ARM WIDTH" in label:
                results["Arm Width"] = val
            elif "ARM DEPTH" in label:
                results["Arm Depth"] = val
            elif "ARM HEIGHT" in label:
                results["Arm Height"] = val
            elif "WIDTH" in label:
                results["Width"] = val
            elif "DEPTH" in label or "PRODUCT DEPTH" in label:
                results["Depth"] = val
            elif "HEIGHT" in label:
                results["Height"] = val
            elif "DIAMETER" in label or "DIA" in label:
                results["Diameter"] = val
    except Exception:
        pass

    # ---- Regex fallback (useful for Fabric pages) ----
    if not any(results.values()):
        try:
            dim_el  = driver.find_element(By.CSS_SELECTOR, "div.dimensions")
            dim_txt = normalize_ws(dim_el.text)
        except Exception:
            dim_txt = normalize_ws(driver.page_source)

        if not results["Width"]:
            results["Width"]    = safe_match(PAT_W,   dim_txt)
        if not results["Depth"]:
            results["Depth"]    = safe_match(PAT_D,   dim_txt)
        if not results["Height"]:
            results["Height"]   = safe_match(PAT_H,   dim_txt)
        if not results["Diameter"]:
            results["Diameter"] = safe_match(PAT_DIA, dim_txt)

    return results

# ================== COM Yardage (Desk Chair) ==================
def scrape_com_yardage(driver, wait):
    try:
        fabrics_btn = driver.find_elements(By.XPATH, "//panel[@panel-title='Fabrics']//button")
        if fabrics_btn:
            driver.execute_script("arguments[0].click();", fabrics_btn[0])
            time.sleep(0.5)
        panels = driver.find_elements(
            By.XPATH,
            "//panel[@panel-title='Fabrics']//ul"
            "[li[contains(translate(text(),'abcdefghijklmnopqrstuvwxyz','ABCDEFGHIJKLMNOPQRSTUVWXYZ'),'COM YARDAGE')]]"
        )
        for ul in panels:
            for el in ul.find_elements(By.XPATH, ".//div[contains(text(),'Body Fabric:')]"):
                m = re.search(r"Body Fabric:\s*(.+)", el.text.strip())
                if m:
                    return m.group(1).strip()
        return ""
    except Exception:
        return ""

# ================== FABRIC DETAILS (Fabric Category) ==================
def scrape_fabric_details(driver, wait):
    """
    Scrapes Fabric Grade, Content Details, Cleaning Code
    from div.col-xs-12 div.fabric-specs — only present on Fabric category pages.
    Returns a dict with those three keys (empty string if not found).
    """
    result = {"Fabric Grade": "", "Content Details": "", "Cleaning Code": ""}
    try:
        wait.until(EC.presence_of_element_located(
            (By.CSS_SELECTOR, "div.col-xs-12 div.fabric-specs")
        ))
        specs_blocks = driver.find_elements(
            By.CSS_SELECTOR,
            "div.col-xs-12 div.fabric-specs div.ng-scope"
        )
        for block in specs_blocks:
            try:
                label_el = block.find_element(
                    By.CSS_SELECTOR, "span.text-regular, span.text-regular.ng-binding"
                )
                value_el = block.find_element(
                    By.CSS_SELECTOR, "span.text-muted.ng-binding"
                )
                label = normalize_ws(label_el.text).lower()
                value = normalize_ws(value_el.text)

                if "fabric grade" in label:
                    result["Fabric Grade"] = value
                elif "content details" in label:
                    result["Content Details"] = value
                elif "cleaning code" in label:
                    result["Cleaning Code"] = value
            except Exception:
                continue
    except Exception:
        pass   # Not a Fabric page — silently skip
    return result

# ================== IMAGE SCRAPER (Enhanced) ==================
def get_image_url(driver) -> str:
    # Primary selectors
    selectors = [
        "img.main-product-image",
        "img.primary-image",
        "img.gallery-main-image",
        "img.product-main-image",
        "div.product-image img",
        "div.product-gallery img.active",
        "div.carousel img.active",
        "div.carousel img.slick-current",
        "div.slick-slide.slick-current img",
        "picture img",
    ]
    for sel in selectors:
        try:
            el  = driver.find_element(By.CSS_SELECTOR, sel)
            src = el.get_attribute("src") or el.get_attribute("data-src") or el.get_attribute("srcset")
            if src:
                return src.strip()
        except Exception:
            pass

    # Gallery thumbnail fallback (Fabric pages often use thumbnails)
    gallery_selectors = [
        "ul.thumbnails img",
        "div.thumbnails img",
        "div.product-thumbnails img",
        "div.gallery-thumbs img",
        "div.slick-track img",
    ]
    for gsel in gallery_selectors:
        try:
            imgs = driver.find_elements(By.CSS_SELECTOR, gsel)
            for el in imgs:
                cls = el.get_attribute("class") or ""
                if "active" in cls or "selected" in cls:
                    src = (el.get_attribute("data-large") or el.get_attribute("data-zoom")
                           or el.get_attribute("src") or el.get_attribute("data-src"))
                    if src:
                        return src.strip()
            if imgs:
                src = (imgs[0].get_attribute("data-large") or imgs[0].get_attribute("data-zoom")
                       or imgs[0].get_attribute("src") or imgs[0].get_attribute("data-src"))
                if src:
                    return src.strip()
        except Exception:
            pass

    # OG meta tag
    try:
        og = driver.find_element(By.XPATH, "//meta[@property='og:image' or @name='og:image']")
        content = og.get_attribute("content")
        if content:
            return content.strip()
    except Exception:
        pass

    # <link rel="image_src">
    try:
        link_el = driver.find_element(By.XPATH, "//link[@rel='image_src']")
        href = link_el.get_attribute("href")
        if href:
            return href.strip()
    except Exception:
        pass

    # JSON-LD structured data
    try:
        scripts = driver.find_elements(By.XPATH, "//script[@type='application/ld+json']")
        for sc in scripts:
            try:
                txt = sc.get_attribute("innerText") or sc.get_attribute("textContent") or ""
                if not txt.strip():
                    continue
                data = json.loads(txt)
                candidates = data if isinstance(data, list) else [data]
                for obj in candidates:
                    if not isinstance(obj, dict):
                        continue
                    typ = obj.get("@type") or ""
                    if isinstance(typ, str) and "Product" in typ:
                        img = obj.get("image")
                        if isinstance(img, str) and img.strip():
                            return img.strip()
                        if isinstance(img, list) and img:
                            return str(img[0]).strip()
                    # @graph support
                    if "@graph" in obj and isinstance(obj["@graph"], list):
                        for node in obj["@graph"]:
                            if isinstance(node, dict) and node.get("@type") == "Product":
                                img = node.get("image")
                                if isinstance(img, str) and img.strip():
                                    return img.strip()
                                if isinstance(img, list) and img:
                                    return str(img[0]).strip()
            except Exception:
                continue
    except Exception:
        pass

    # Last resort — largest <img> on page
    try:
        imgs    = driver.find_elements(By.TAG_NAME, "img")
        best    = ""
        best_w  = 0
        for im in imgs:
            src = im.get_attribute("src") or im.get_attribute("data-src") or ""
            if not src:
                continue
            w = im.get_attribute("width")  or im.get_attribute("data-width")  or ""
            h = im.get_attribute("height") or im.get_attribute("data-height") or ""
            try:
                wv = int(re.sub(r"\D", "", str(w))) if w else 0
                hv = int(re.sub(r"\D", "", str(h))) if h else 0
                score = max(wv, hv)
            except Exception:
                score = 0
            if re.search(r"(product|large|zoom|gallery|main)", src, re.I):
                score += 500
            if score > best_w:
                best_w = score
                best   = src
        if best:
            return best.strip()
    except Exception:
        pass

    return ""

# ================== MAIN LOOP ==================
BATCH_SIZE = 5
try:
    for idx, row in df.iterrows():
        url = str(row.get("Product URL", "")).strip()
        if not url or url.lower().startswith("nan"):
            print(f"[-] Skipping row {idx+1}: empty Product URL")
            continue

        try:
            driver.get(url)
            time.sleep(1)

            # ====== DESCRIPTION ======
            description = ""
            try:
                desc_panel = wait.until(
                    EC.presence_of_element_located((By.XPATH, "//panel[@panel-title='Description']"))
                )
                panel_body = desc_panel.find_element(By.XPATH, ".//div[contains(@class,'panel-body')]")
                description = normalize_ws(panel_body.get_attribute("innerText") or panel_body.text)
            except Exception:
                try:
                    desc_el = wait.until(
                        EC.presence_of_element_located((By.CSS_SELECTOR, "p.one-up-long-desc"))
                    )
                    description = normalize_ws(desc_el.text)
                except Exception:
                    description = ""
            df.at[idx, "Description"] = description

            # ====== WEIGHT ======
            weight = ""
            try:
                weight_el = driver.find_element(
                    By.XPATH, "//div[contains(text(),'Weight')]/following-sibling::div"
                )
                weight = normalize_ws(weight_el.text)
            except Exception:
                weight = ""
            df.at[idx, "Weight"] = weight

            # ====== IMAGE ======
            image_url = ""
            try:
                image_url = get_image_url(driver)
            except Exception:
                image_url = ""
            df.at[idx, "Image URL"] = image_url

            # ====== PRODUCT FAMILY ID ======
            try:
                name_el = driver.find_element(
                    By.CSS_SELECTOR, "h1.product-name, div.product-title, div.one-up-title"
                )
                product_family_id = normalize_ws(name_el.text)
            except Exception:
                product_family_id = normalize_ws(row.get("Product Name", ""))
            df.at[idx, "Product Family ID"] = product_family_id

            # ====== FINISH ======
            finish_list = []
            try:
                for el in driver.find_elements(
                    By.CSS_SELECTOR, "div.items.with-images div.text-center.ng-binding"
                ):
                    text = normalize_ws(el.text)
                    if text:
                        finish_list.append(text)
            except Exception:
                pass
            df.at[idx, "Finish"] = ", ".join(finish_list)

            # ====== DIMENSIONS (works for both Desk Chair and Fabric) ======
            dims = scrape_dimensions_panel_all(driver, wait)
            # Fabric category products don't have physical dimensions — clear them
            is_fabric = "FABRIC" in str(row.get("Product Name", "")).upper()
            for k, v in dims.items():
                if is_fabric and k in ("Width", "Depth", "Height", "Diameter",
                                       "Seat Width", "Seat Depth", "Seat Height",
                                       "Arm Width", "Arm Depth", "Arm Height"):
                    df.at[idx, k] = ""
                else:
                    df.at[idx, k] = v

            # ====== COM (Desk Chair — empty for Fabric pages) ======
            com_yard = scrape_com_yardage(driver, wait)
            df.at[idx, "COM"] = com_yard

            # ====== FABRIC DETAILS (Fabric category — empty for Desk Chair pages) ======
            fabric_info = scrape_fabric_details(driver, wait)
            df.at[idx, "Fabric Grade"]    = fabric_info["Fabric Grade"]
            df.at[idx, "Content Details"] = fabric_info["Content Details"]
            df.at[idx, "Cleaning Code"]   = fabric_info["Cleaning Code"]

            print(
                f"[+] {idx+1}/{len(df)} | {row.get('Product Name', '')} | "
                f"W:{df.at[idx,'Width']} D:{df.at[idx,'Depth']} H:{df.at[idx,'Height']} "
                f"SW:{df.at[idx,'Seat Width']} SH:{df.at[idx,'Seat Height']} "
                f"AW:{df.at[idx,'Arm Width']} AH:{df.at[idx,'Arm Height']} "
                f"COM:{com_yard} | "
                f"FabGrade:{fabric_info['Fabric Grade']} "
                f"Content:{fabric_info['Content Details']} "
                f"Clean:{fabric_info['Cleaning Code']} | "
                f"Img:{'yes' if image_url else 'no'}"
            )

        except Exception as e:
            print(f"[!] Error on row {idx+1}: {e}")
            for c in required_cols:
                val = df.at[idx, c]
                if pd.isna(val) or val is None:
                    df.at[idx, c] = ""

        if (idx + 1) % BATCH_SIZE == 0:
            df[required_cols].to_excel(OUTPUT_FILE, index=False)
            print(f"[✓] Batch {(idx+1)//BATCH_SIZE} saved.")

finally:
    try:
        driver.quit()
    except Exception:
        pass
    df[required_cols].to_excel(OUTPUT_FILE, index=False)
    print(f"[✓] Done! Final updated file saved at {OUTPUT_FILE}")