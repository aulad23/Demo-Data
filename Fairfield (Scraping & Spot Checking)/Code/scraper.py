# -*- coding: utf-8 -*-
"""
scraper.py — Fairfield
Selenium-based scraper for fairfieldchair.com — listing + product detail in one pass.
Demo: D:/Demo_Data/Fairfield (Scraping & Spot Checking)/Data/Fairfield_demo.xlsx
Full: D:/Demo_Data/Fairfield (Scraping & Spot Checking)/Data/Fairfield.xlsx
"""

import re
import time
import pandas as pd
from pathlib import Path
from urllib.parse import urljoin
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

# ── CONFIG ───────────────────────────────────────────────────────────────────────
DEMO_MODE    = False
DEMO_PER_CAT = 3
BASE_DOMAIN  = "https://fairfieldchair.com"
MANUFACTURER = "Fairfield"
DEMO_FILE    = Path("D:/Demo_Data/Fairfield (Scraping & Spot Checking)/Data/Fairfield_demo.xlsx")
OUTPUT_FILE  = Path("D:/Demo_Data/Fairfield (Scraping & Spot Checking)/Data/Fairfield.xlsx")
PAGE_WAIT    = 25
HEADLESS     = True

# ── COLLECTIONS — (category_name, [url1, url2, ...]) ─────────────────────────────
# Multiple URLs per category → merged into one sheet (deduped by SKU)
COLLECTIONS = [
    ("Nightstands",              ["https://fairfieldchair.com/products/residential/shop-by-product/casegoods/nightstands"]),
    ("Coffee & Cocktail Tables", ["https://fairfieldchair.com/products/residential/shop-by-product/casegoods/cocktail-tables"]),
    ("Side & End Tables",        ["https://fairfieldchair.com/products/residential/shop-by-product/casegoods/end-tables"]),
    ("Dining Tables",            ["https://fairfieldchair.com/products/residential/shop-by-product/casegoods/dining-tables"]),
    ("Consoles",                 ["https://fairfieldchair.com/products/commercial/casegoods/consoles-chests"]),
    ("Beds & Headboards",        ["https://fairfieldchair.com/products/residential/shop-by-room/bedroom/beds"]),
    ("Desks",                    ["https://fairfieldchair.com/products/commercial/casegoods/desks"]),
    ("Cabinets",                 ["https://fairfieldchair.com/products/residential/shop-by-product/casegoods/credenzas-consoles",
                                   "https://fairfieldchair.com/products/residential/shop-by-product/casegoods/bar-cabinets"]),
    ("Dressers & Chests",        ["https://fairfieldchair.com/products/residential/shop-by-product/casegoods/dressers-chests"]),
    ("Accent Tables",            ["https://fairfieldchair.com/products/residential/shop-by-product/casegoods/activity-tables",
                                   "https://fairfieldchair.com/products/residential/shop-by-product/casegoods/bar-counter-tables"]),
    ("Dining Chairs",            ["https://fairfieldchair.com/products/residential/shop-by-room/dining/dining-chairs"]),
    ("Bar Stools",               ["https://fairfieldchair.com/products/residential/shop-by-room/dining/bar-counter-stools"]),
    ("Sofas & Loveseats",        ["https://fairfieldchair.com/products/residential/shop-by-product/seating/sofas-loveseats",
                                   "https://fairfieldchair.com/products/residential/shop-by-product/seating/sleeper-sofas",
                                   "https://fairfieldchair.com/products/residential/shop-by-product/seating/settees-chaises"]),
    ("Sectionals",               ["https://fairfieldchair.com/products/residential/shop-by-product/seating/sectionals"]),
    ("Benches",                  ["https://fairfieldchair.com/products/residential/shop-by-product/seating/benches"]),
    ("Lounge Chairs",            ["https://fairfieldchair.com/products/residential/shop-by-product/seating/chairs/lounge-occasional-chairs",
                                   "https://fairfieldchair.com/products/residential/shop-by-product/seating/motion-seating"]),
    ("Ottomans",                 ["https://fairfieldchair.com/products/residential/shop-by-product/seating/ottomans"]),
    ("Desk Chairs",              ["https://fairfieldchair.com/products/residential/shop-by-product/seating/desk-chairs"]),
    ("Pillows & Throws",         ["https://fairfieldchair.com/products/residential/shop-by-product/seating/throw-pillows"]),
]

# ── COLUMNS ──────────────────────────────────────────────────────────────────────
COLUMNS = [
    "Index", "Category", "Manufacturer", "Source", "Image Url",
    "Product Name", "SKU", "Product Family Id", "Description",
    "Weight", "Width", "Depth", "Height", "Finish", "Dimensions", "Materials", "Details",
    "Cube", "Custom Finishes", "Nailhead Small", "Nailhead Medium",
    "Country of origin", "Tearsheet URL",
    "Arm Height", "Inside seat width", "Inside seat depth", "Seat height",
    "Inside back height", "Nailhead application", "COM",
    "Standard seat", "Standard back", "Seat construction", "Back construction", "Spring construction",
]

# ── DETAIL FIELD MAP — label on page → (column, type) ────────────────────────────
DETAIL_MAP = {
    "Weight":               ("Weight",               "numeric"),
    "Width":                ("Width",                "numeric"),
    "Depth":                ("Depth",                "numeric"),
    "Height":               ("Height",               "numeric"),
    "Standard Finish":      ("Finish",               "text"),
    "Materials":            ("Materials",            "text"),
    "Cube":                 ("Cube",                 "text"),
    "Custom Finishes":      ("Custom Finishes",      "text"),
    "Nailhead Small":       ("Nailhead Small",       "text"),
    "Nailhead Medium":      ("Nailhead Medium",      "text"),
    "Country of origin":    ("Country of origin",    "text"),
    "Arm height":           ("Arm Height",           "numeric"),
    "Inside seat width":    ("Inside seat width",    "numeric"),
    "Inside seat depth":    ("Inside seat depth",    "numeric"),
    "Seat height":          ("Seat height",          "numeric"),
    "Inside back height":   ("Inside back height",   "numeric"),
    "Nailhead application": ("Nailhead application", "text"),
    "COM":                  ("COM",                  "com"),
    "Standard seat":        ("Standard seat",        "text"),
    "Standard back":        ("Standard back",        "text"),
    "Seat construction":    ("Seat construction",    "text"),
    "Back construction":    ("Back construction",    "text"),
    "Spring construction":  ("Spring construction",  "text"),
}

# ── HELPERS ───────────────────────────────────────────────────────────────────────
def to_numeric(val: str) -> str:
    m = re.search(r"[\d.]+", re.sub(r'["\s]', "", str(val)))
    return m.group() if m else ""

def to_com(val: str) -> str:
    m = re.search(r"[\d.]+", str(val))
    return m.group() if m else ""

def make_driver() -> webdriver.Chrome:
    opts = webdriver.ChromeOptions()
    if HEADLESS:
        opts.add_argument("--headless=new")
    opts.add_argument("--window-size=1920,1080")
    opts.add_argument("--disable-gpu")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--lang=en-US")
    opts.add_argument(
        "--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
    )
    return webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=opts)

def slow_scroll(driver):
    y = 0
    last = driver.execute_script("return document.body.scrollHeight")
    while y < last:
        driver.execute_script(f"window.scrollTo(0,{y});")
        time.sleep(0.3)
        y += 800
        last = driver.execute_script("return document.body.scrollHeight")
    driver.execute_script("window.scrollTo(0,document.body.scrollHeight);")
    time.sleep(1)

def get_img(driver, card_el, timeout: int = 10) -> str:
    try:
        img = card_el.find_element(By.CSS_SELECTOR, "img.product-widget-image")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", img)
        time.sleep(0.15)
        end = time.time() + timeout
        while time.time() < end:
            src = (driver.execute_script(
                "return arguments[0].currentSrc || arguments[0].src || ''", img) or "").strip()
            if not src:
                src = (img.get_attribute("src") or img.get_attribute("data-src") or "").strip()
            if not src:
                srcset = (img.get_attribute("srcset") or "").strip()
                if srcset:
                    src = srcset.split(",")[0].strip().split(" ")[0]
            natw = driver.execute_script("return arguments[0].naturalWidth || 0;", img)
            if src and not src.endswith(".svg") and int(natw) > 10:
                return urljoin(BASE_DOMAIN, src) if src.startswith("/") else src
            time.sleep(0.2)
    except Exception:
        pass
    return ""

# ── LISTING SCRAPER ───────────────────────────────────────────────────────────────
def scrape_listing(driver, base_url: str, limit: int = 0) -> list[dict]:
    products  = []
    seen      = set()
    page      = 1
    while True:
        url = f"{base_url}?sortKey=name&sortDirection=ASC&pageSize=96&page={page}"
        print(f"  Listing p{page} ({len(products)} so far)")
        driver.get(url)
        try:
            WebDriverWait(driver, PAGE_WAIT).until(
                EC.presence_of_all_elements_located(
                    (By.CSS_SELECTOR, "div.product-widget, div.product-card")
                )
            )
        except Exception:
            print("  No products found, stopping.")
            break
        slow_scroll(driver)
        time.sleep(2)

        soup     = BeautifulSoup(driver.page_source, "html.parser")
        cards_bs = (soup.find_all("div", class_="product-widget") +
                    soup.find_all("div", class_="product-card"))
        cards_se = driver.find_elements(By.CSS_SELECTOR, "div.product-widget, div.product-card")
        if not cards_bs:
            break

        new_count = 0
        for i in range(min(len(cards_bs), len(cards_se))):
            try:
                card   = cards_bs[i]
                card_e = cards_se[i]
                a      = card.find("a", href=True)
                src    = urljoin(BASE_DOMAIN, a["href"]) if a else ""
                name_t = card.find("h4", class_="product-title") or card.find("h3", class_="product-title")
                name   = name_t.get_text(strip=True) if name_t else ""
                sku_t  = card.find("h5", class_="product-sku") or card.find("span", class_="sku")
                sku    = sku_t.get_text(strip=True) if sku_t else ""
                img    = get_img(driver, card_e)
                key    = sku or src
                if not key or key in seen:
                    continue
                seen.add(key)
                products.append({"Source": src, "Image Url": img,
                                  "Product Name": name, "SKU": sku})
                new_count += 1
                if limit and len(products) >= limit:
                    break
            except Exception as e:
                print(f"  card error: {e}")

        print(f"  +{new_count} (total {len(products)})")
        if new_count == 0 or (limit and len(products) >= limit):
            break
        page += 1
        time.sleep(1)
    return products

# ── PRODUCT PAGE SCRAPER ──────────────────────────────────────────────────────────
def click_accordions(driver):
    try:
        for hdr in driver.find_elements(By.CSS_SELECTOR, "div[data-test='row']"):
            try:
                if any(k in hdr.text for k in ("Details", "Inspiration")):
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", hdr)
                    time.sleep(0.3)
                    driver.execute_script("arguments[0].click();", hdr)
                    time.sleep(0.5)
            except Exception:
                pass
    except Exception:
        pass

def get_detail_value(soup, label: str) -> str:
    for p in soup.find_all("p", class_="mb-2"):
        lbl = p.find("span", class_="generic-description")
        val = p.find("span", class_="generic-description-value")
        if lbl and val and label.lower() in lbl.get_text(strip=True).lower():
            return val.get_text(strip=True)
    return ""

def get_dimensions(soup) -> str:
    for h4 in soup.find_all("h4", class_="generic-description"):
        if "Dimensions" in h4.get_text():
            v = h4.find("span", class_="generic-description-value")
            if v:
                return v.get_text(strip=True)
    for h4 in soup.find_all("h4"):
        if "Dimensions:" in h4.get_text():
            v = h4.find("span", class_="generic-description-value")
            if v:
                return v.get_text(strip=True)
            m = re.search(r"Dimensions:\s*(.+)", h4.get_text())
            if m:
                return m.group(1).strip()
    return ""

def get_description(soup) -> str:
    for acc in soup.find_all("div", class_="container-fluid accordion"):
        hdr = acc.find("div", class_=lambda c: c and "accordion-header" in c)
        if hdr and "inspiration" in hdr.get_text(strip=True).lower():
            content = acc.find("div", class_=lambda c: c and "accordion-content" in c)
            if content:
                p = content.find("p", class_="generic-description")
                return p.get_text(strip=True) if p else content.get_text(strip=True)
    return ""

def get_details_full(soup) -> str:
    for acc in soup.find_all("div", class_="container-fluid accordion"):
        hdr = acc.find("div", class_=lambda c: c and "accordion-header" in c)
        if not hdr:
            continue
        htxt = hdr.get_text(strip=True)
        if "Details" in htxt and "Inspiration" not in htxt:
            content = acc.find("div", class_=lambda c: c and "accordion-content" in c)
            if content:
                parts = []
                intro = content.find("p", class_=lambda c: c and "mb-20" in str(c))
                if intro:
                    parts.append(intro.get_text(strip=True))
                    parts.append("")
                for item in content.find_all("p", class_="mb-2"):
                    lbl = item.find("span", class_="generic-description")
                    val = item.find("span", class_="generic-description-value")
                    if lbl and val:
                        parts.append(f"{lbl.get_text(strip=True)} {val.get_text(strip=True)}")
                if parts:
                    return "\n".join(parts)
    return ""

def get_tearsheet(driver, soup) -> str:
    for lnk in driver.find_elements(By.CSS_SELECTOR, "a.download-link"):
        try:
            if "Tearsheet" in lnk.find_element(By.CSS_SELECTOR, "h2.nav-link").text:
                href = lnk.get_attribute("href")
                if href:
                    return href
        except Exception:
            pass
    for lnk in soup.find_all("a", href=True):
        if "tearsheet" in lnk["href"].lower():
            return lnk["href"]
    try:
        result = driver.execute_script("""
            for (var l of document.querySelectorAll('a'))
                if ((l.innerText||'').includes('Tearsheet') && l.href) return l.href;
            return '';
        """)
        if result:
            return result
    except Exception:
        pass
    return ""

def scrape_product(driver, url: str) -> dict:
    data = {}
    try:
        driver.get(url)
        WebDriverWait(driver, PAGE_WAIT).until(
            EC.presence_of_element_located(
                (By.CSS_SELECTOR, "div[data-test='container'], div.accordion")
            )
        )
        time.sleep(2)
        click_accordions(driver)
        time.sleep(0.8)
        click_accordions(driver)
        time.sleep(0.8)

        soup = BeautifulSoup(driver.page_source, "html.parser")
        data["Description"]  = get_description(soup)
        data["Dimensions"]   = get_dimensions(soup)
        data["Details"]      = get_details_full(soup)
        data["Tearsheet URL"] = get_tearsheet(driver, soup)

        for label, (col, typ) in DETAIL_MAP.items():
            raw = get_detail_value(soup, label)
            if not raw:
                continue
            if typ == "numeric":
                data[col] = to_numeric(raw)
            elif typ == "com":
                data[col] = to_com(raw)
            else:
                data[col] = raw
    except Exception as e:
        print(f"  product error: {e}")
    return data

# ── SAVE EXCEL ────────────────────────────────────────────────────────────────────
def save_excel(all_rows: list[dict], save_path: Path) -> None:
    save_path.parent.mkdir(parents=True, exist_ok=True)
    cat_order = list(dict.fromkeys(r["Category"] for r in all_rows))
    n = len(COLUMNS)

    with pd.ExcelWriter(save_path, engine="openpyxl") as writer:
        for cat in cat_order:
            cat_rows = [r for r in all_rows if r["Category"] == cat]
            cat_link = cat_rows[0].get("_link", "") if cat_rows else ""
            meta = [
                ["Brand:", MANUFACTURER] + [""] * (n - 2),
                ["Link:",  cat_link]     + [""] * (n - 2),
                [""] * n,
                COLUMNS,
            ]
            df = pd.DataFrame(cat_rows, columns=COLUMNS).fillna("")
            df["Index"] = range(1, len(df) + 1)
            rows = meta + df.values.tolist()
            pd.DataFrame(rows).to_excel(
                writer, sheet_name=cat[:31], index=False, header=False
            )
    print(f"Saved {len(all_rows)} products across {len(cat_order)} sheets -> {save_path}")

# ── MAIN ──────────────────────────────────────────────────────────────────────────
def main():
    print(f"Fairfield scraper | DEMO_MODE={DEMO_MODE}")
    all_rows    = []
    global_seen = set()
    limit       = DEMO_PER_CAT if DEMO_MODE else 0

    driver = make_driver()
    try:
        for i, (category, base_urls) in enumerate(COLLECTIONS):
            print(f"\n[{i+1}/{len(COLLECTIONS)}] {category}  urls={len(base_urls)}")
            display_link = ", ".join(base_urls)

            # Collect from all URLs, dedup within category by SKU
            # In demo mode: stop as soon as we have enough products
            raw_products = []
            seen_in_cat  = set()
            for base_url in base_urls:
                remaining = (limit - len(raw_products)) if limit else 0
                batch = scrape_listing(driver, base_url, limit=remaining)
                for p in batch:
                    key = p["SKU"] or p["Source"]
                    if key and key not in seen_in_cat:
                        seen_in_cat.add(key)
                        raw_products.append(p)
                if limit and len(raw_products) >= limit:
                    break
            print(f"  Total unique in category: {len(raw_products)}")

            if not raw_products:
                print("  No products, skipping.")
                continue

            added = 0
            for p in raw_products:
                sku = p["SKU"] or p["Source"]
                if sku in global_seen:
                    continue
                global_seen.add(sku)

                specs = scrape_product(driver, p["Source"])
                name  = p["Product Name"]

                row = {c: "" for c in COLUMNS}
                row.update({
                    "Category":          category,
                    "Manufacturer":      MANUFACTURER,
                    "Source":            p["Source"],
                    "Image Url":         p["Image Url"],
                    "Product Name":      name,
                    "SKU":               p["SKU"],
                    "Product Family Id": name,
                    "_link":             display_link,
                })
                row.update(specs)
                all_rows.append(row)
                added += 1

                print(
                    f"  [{len(all_rows)}] {name[:45]}  SKU:{p['SKU']}  "
                    f"W:{row.get('Width','')} D:{row.get('Depth','')} H:{row.get('Height','')}  "
                    f"Finish:{row.get('Finish','')[:20]}"
                )
                time.sleep(0.5)

            print(f"  -> {added} added")

            if not DEMO_MODE and len(all_rows) % 50 == 0 and all_rows:
                save_excel(all_rows, OUTPUT_FILE)
                print("  Autosaved.")

    finally:
        driver.quit()

    if not all_rows:
        print("WARNING: 0 products found.")
        return

    out = DEMO_FILE if DEMO_MODE else OUTPUT_FILE
    save_excel(all_rows, out)
    print(f"\n{'Demo' if DEMO_MODE else 'Full run'} done -> {out}")


if __name__ == "__main__":
    main()
