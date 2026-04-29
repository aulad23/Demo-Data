from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from urllib.parse import urlparse, urlunparse
import pandas as pd
import time
import re
import json

# ================== Paths ==================
INPUT_FILE  = "bernhardt_Fabric.xlsx"
OUTPUT_FILE = "bernhardt_Fabric_Final.xlsx"

# ================== Load Excel ==================
df = pd.read_excel(INPUT_FILE)

required_cols = [
    "Product URL", "Image URL", "Product Name", "SKU", "Product Family ID",
    "Description", "Weight", "Width", "Depth", "Diameter", "Length", "Height", "Finish",
    "Seat Width", "Seat Depth", "Seat Height",
    "Arm Width", "Arm Depth", "Arm Height", "COM",
    "Fabric Grade", "Content Details", "Cleaning Code",
    "About This Item",
    "Options",
    "Care & Cleaning",
    "Tearsheet Link",
    "Features",
    "Pieces Shown",
    "Interior Bed Width",
    "Interior Bed Depth",
    "Footboard Height",
    "Floor To Top Of Slat",
    "Top Of Slat To Top Of Side Rail",
    "Between Arms",
    "Fabrics",
    "Leathers",
    "Seat Cushion",
    "Back Pillows",
    "Throw Pillows",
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
    # ── SPEED: disable images & fonts to load pages faster ──
    prefs = {
        "profile.managed_default_content_settings.images": 2,
        "profile.managed_default_content_settings.fonts": 2,
    }
    opts.add_experimental_option("prefs", prefs)
    opts.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    )
    driver = webdriver.Chrome(options=opts)
    driver.implicitly_wait(0)   # 0 = no implicit wait, we control manually
    return driver

driver = make_driver(headless=False)

# ── SPEED: short timeouts — panels that don't exist fail fast ──
wait       = WebDriverWait(driver, 4)   # main panels (was 12)
wait_short = WebDriverWait(driver, 2)   # optional panels (Fabrics, Leathers, etc.)
wait_tear  = WebDriverWait(driver, 3)   # tearsheet only

# ================== Helpers ==================
PAT_W   = re.compile(r'W:\s*([\d.,]+(?:\s*(?:in|cm|mm))?)',       flags=re.I)
PAT_D   = re.compile(r'D:\s*([\d.,]+(?:\s*(?:in|cm|mm))?)',       flags=re.I)
PAT_H   = re.compile(r'H:\s*([\d.,]+(?:\s*(?:in|cm|mm))?)',       flags=re.I)
PAT_DIA = re.compile(r'Dia\.?:\s*([\d.,]+(?:\s*(?:in|cm|mm))?)',  flags=re.I)
PAT_L   = re.compile(r'L:\s*([\d.,]+(?:\s*(?:in|cm|mm))?)',       flags=re.I)

def strip_unit(val: str) -> str:
    if not val:
        return ""
    return re.sub(r'\s*(in|cm|mm)\b.*$', '', val.strip(), flags=re.I).strip()

def normalize_ws(s: str) -> str:
    if s is None:
        return ""
    s = s.replace("\xa0", " ").replace("&nbsp;", " ")
    return re.sub(r"[ \t]+", " ", s).strip()

def to_title_case(val: str) -> str:
    if not isinstance(val, str) or not val.strip():
        return val
    return val.strip().title()

def safe_match(pattern, text):
    m = pattern.search(text)
    if m:
        val = m.group(1).strip()
        if re.search(r"\d", val):
            return strip_unit(val[:23])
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

def clean_url(url: str) -> str:
    try:
        p = urlparse(url)
        return urlunparse((p.scheme, p.netloc, p.path, "", "", ""))
    except Exception:
        return url

# ── SPEED: instant DOM check before any waiting ──
def panel_exists(driver, keyword: str) -> bool:
    try:
        els = driver.find_elements(
            By.XPATH,
            f"//*[contains(@class,'panel') or self::panel]"
            f"[.//*[contains(normalize-space(.),'{keyword}')]]"
        )
        return len(els) > 0
    except Exception:
        return False

# ================== Generic Panel Helper ==================
def _find_panel_body(driver, keyword_a: str, keyword_b: str = ""):
    if keyword_b:
        xpath = (
            "//div[contains(@class,'panel')]"
            f"[.//button[.//*[contains(normalize-space(.),'{keyword_a}')"
            f"           and contains(normalize-space(.),'{keyword_b}')]]]"
            "//div[contains(@class,'panel-body')]"
        )
    else:
        xpath = (
            "//div[contains(@class,'panel')]"
            f"[.//button[.//*[contains(normalize-space(.),'{keyword_a}')]]]"
            "//div[contains(@class,'panel-body')]"
        )
    try:
        return driver.find_element(By.XPATH, xpath)
    except Exception:
        return None

def _expand_and_read(driver, panel_body) -> str:
    if panel_body is None:
        return ""
    try:
        aria = panel_body.get_attribute("aria-hidden") or ""
        if aria.lower() == "true":
            try:
                btn = panel_body.find_element(
                    By.XPATH, "./preceding-sibling::button | ../button"
                )
                driver.execute_script("arguments[0].click();", btn)
                time.sleep(0.3)
            except Exception:
                pass
        items = panel_body.find_elements(By.TAG_NAME, "li")
        texts = [normalize_ws(li.get_attribute("innerText") or li.text) for li in items]
        texts = [t for t in texts if t]
        if texts:
            return " ".join(texts)
        return normalize_ws(panel_body.get_attribute("innerText") or panel_body.text)
    except Exception:
        return ""

def _expand_panel_attr(driver, panel_title: str) -> bool:
    try:
        btn = driver.find_element(
            By.XPATH,
            f"//panel[@panel-title='{panel_title}']//button | "
            f"//div[@panel-title='{panel_title}']//button | "
            f"//*[contains(@class,'panel')]"
            f"[.//*[normalize-space(text())='{panel_title}']]//button"
        )
        driver.execute_script("arguments[0].scrollIntoView({{block:'center'}});", btn)
        driver.execute_script("arguments[0].click();", btn)
        time.sleep(0.3)
        return True
    except Exception:
        return False

def _get_panel_body_text(driver, w, panel_title: str) -> str:
    xpaths = [
        f"//panel[@panel-title='{panel_title}']//div[contains(@class,'panel-body')]",
        f"//div[@panel-title='{panel_title}']//div[contains(@class,'panel-body')]",
        f"//div[contains(@class,'panel')][.//*[normalize-space(text())='{panel_title}']]"
        f"//div[contains(@class,'panel-body')]",
        f"//*[contains(@class,'panel-heading') or contains(@class,'panel-title')]"
        f"[normalize-space(.)='{panel_title}']"
        f"/following-sibling::*[contains(@class,'panel-body') or contains(@class,'panel-collapse')]",
    ]
    for xp in xpaths:
        try:
            el = w.until(EC.presence_of_element_located((By.XPATH, xp)))
            text = normalize_ws(el.get_attribute("innerText") or el.text)
            if text:
                return text
        except Exception:
            continue
    return ""

def scrape_panel_text(driver, w, panel_title: str) -> str:
    _expand_panel_attr(driver, panel_title)
    return _get_panel_body_text(driver, w, panel_title)

# ================== DIMENSIONS PANEL ==================
def scrape_dimensions_panel_all(driver, w):
    results = {
        "Width": "", "Depth": "", "Height": "", "Diameter": "", "Length": "",
        "Seat Width": "", "Seat Depth": "", "Seat Height": "",
        "Arm Width": "", "Arm Depth": "", "Arm Height": "",
        "Interior Bed Width": "", "Interior Bed Depth": "",
        "Footboard Height": "", "Floor To Top Of Slat": "",
        "Top Of Slat To Top Of Side Rail": "", "Between Arms": "",
    }
    try:
        try:
            btn = driver.find_element(By.XPATH, "//panel[@panel-title='Dimensions']//button")
            driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
            driver.execute_script("arguments[0].click();", btn)
            time.sleep(0.3)
        except Exception:
            pass
        panel_body = w.until(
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
            raw   = normalize_ws(_first_in_value(items[1:]))
            val   = strip_unit(raw)
            if not val:
                continue
            if   "INTERIOR BED WIDTH"              in label: results["Interior Bed Width"]              = val
            elif "INTERIOR BED DEPTH"              in label: results["Interior Bed Depth"]              = val
            elif "FOOTBOARD HEIGHT"                in label: results["Footboard Height"]                = val
            elif "FLOOR TO TOP OF SLAT"            in label: results["Floor To Top Of Slat"]            = val
            elif "TOP OF SLAT TO TOP OF SIDE RAIL" in label: results["Top Of Slat To Top Of Side Rail"] = val
            elif "BETWEEN ARMS"                    in label: results["Between Arms"]                    = val
            elif "SEAT WIDTH"  in label: results["Seat Width"]  = val
            elif "SEAT DEPTH"  in label: results["Seat Depth"]  = val
            elif "SEAT HEIGHT" in label: results["Seat Height"] = val
            elif "ARM WIDTH"   in label: results["Arm Width"]   = val
            elif "ARM DEPTH"   in label: results["Arm Depth"]   = val
            elif "ARM HEIGHT"  in label: results["Arm Height"]  = val
            elif "WIDTH"       in label: results["Width"]       = val
            elif "DEPTH" in label or "PRODUCT DEPTH" in label: results["Depth"] = val
            elif "HEIGHT"      in label: results["Height"]      = val
            elif "DIAMETER" in label or "DIA" in label: results["Diameter"] = val
            elif "LENGTH"      in label: results["Length"]      = val
    except Exception:
        pass

    if not any(results.values()):
        try:
            dim_el  = driver.find_element(By.CSS_SELECTOR, "div.dimensions")
            dim_txt = normalize_ws(dim_el.text)
        except Exception:
            dim_txt = normalize_ws(driver.page_source)
        if not results["Width"]:    results["Width"]    = safe_match(PAT_W,   dim_txt)
        if not results["Depth"]:    results["Depth"]    = safe_match(PAT_D,   dim_txt)
        if not results["Height"]:   results["Height"]   = safe_match(PAT_H,   dim_txt)
        if not results["Diameter"]: results["Diameter"] = safe_match(PAT_DIA, dim_txt)
        if not results["Length"]:   results["Length"]   = safe_match(PAT_L,   dim_txt)

    return results

# ================== COM Yardage ==================
def scrape_com_yardage(driver, w):
    if not panel_exists(driver, "COM"):
        return ""
    try:
        fabrics_btn = driver.find_elements(By.XPATH, "//panel[@panel-title='Fabrics']//button")
        if fabrics_btn:
            driver.execute_script("arguments[0].click();", fabrics_btn[0])
            time.sleep(0.3)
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
    except Exception:
        pass
    return ""

# ================== FABRIC DETAILS ==================
def scrape_fabric_details(driver, w):
    result = {"Fabric Grade": "", "Content Details": "", "Cleaning Code": ""}
    if not panel_exists(driver, "Fabric"):
        return result
    try:
        w.until(EC.presence_of_element_located(
            (By.CSS_SELECTOR, "div.col-xs-12 div.fabric-specs")
        ))
        for block in driver.find_elements(
            By.CSS_SELECTOR, "div.col-xs-12 div.fabric-specs div.ng-scope"
        ):
            try:
                label = normalize_ws(
                    block.find_element(
                        By.CSS_SELECTOR, "span.text-regular, span.text-regular.ng-binding"
                    ).text
                ).lower()
                value = normalize_ws(
                    block.find_element(By.CSS_SELECTOR, "span.text-muted.ng-binding").text
                )
                if   "fabric grade"    in label: result["Fabric Grade"]    = value
                elif "content details" in label: result["Content Details"] = value
                elif "cleaning code"   in label: result["Cleaning Code"]   = value
            except Exception:
                continue
    except Exception:
        pass
    return result

# ================== FABRICS PANEL ==================
def scrape_fabrics_panel(driver, w) -> str:
    if not panel_exists(driver, "Fabrics"):
        return ""
    text = scrape_panel_text(driver, w, "Fabrics")
    if text:
        return text
    body_el = _find_panel_body(driver, "Fabrics")
    return _expand_and_read(driver, body_el)

# ================== LEATHERS PANEL ==================
def scrape_leathers_panel(driver, w) -> str:
    if not panel_exists(driver, "Leathers"):
        return ""
    text = scrape_panel_text(driver, w, "Leathers")
    if text:
        return text
    body_el = _find_panel_body(driver, "Leathers")
    return _expand_and_read(driver, body_el)

# ================== ABOUT THIS ITEM ==================
def scrape_about_this_item(driver, w) -> str:
    if not panel_exists(driver, "About"):
        return ""
    for kw in ("About this item", "About This Item", "About"):
        body_el = _find_panel_body(driver, kw)
        text = _expand_and_read(driver, body_el)
        if text:
            return text
    try:
        all_buttons = driver.find_elements(
            By.XPATH, "//div[contains(@class,'panel')]//button"
        )
        for btn in all_buttons:
            btn_text = normalize_ws(btn.get_attribute("innerText") or btn.text).lower()
            if "about" in btn_text:
                try:
                    parent_panel = btn.find_element(
                        By.XPATH, "./ancestor::div[contains(@class,'panel')][1]"
                    )
                    body = parent_panel.find_element(
                        By.XPATH, ".//div[contains(@class,'panel-body')]"
                    )
                    aria = body.get_attribute("aria-hidden") or ""
                    if aria.lower() == "true":
                        driver.execute_script("arguments[0].click();", btn)
                        time.sleep(0.3)
                        body = parent_panel.find_element(
                            By.XPATH, ".//div[contains(@class,'panel-body')]"
                        )
                    items = body.find_elements(By.TAG_NAME, "li")
                    texts = [normalize_ws(li.get_attribute("innerText") or li.text) for li in items]
                    texts = [t for t in texts if t]
                    if texts:
                        return " ".join(texts)
                    full = normalize_ws(body.get_attribute("innerText") or body.text)
                    if full:
                        return full
                except Exception:
                    continue
    except Exception:
        pass
    return ""

# ================== OPTIONS ==================
def scrape_options(driver, w) -> str:
    if not panel_exists(driver, "Options"):
        return ""
    text = scrape_panel_text(driver, w, "Options")
    if text:
        return text
    option_texts = []
    for sel in (
        "div.product-options .option-label", "ul.options-list li",
        "div.options-panel li", "select.product-option option",
        "div[class*='option'] span.ng-binding",
    ):
        try:
            els = driver.find_elements(By.CSS_SELECTOR, sel)
            for el in els:
                t = normalize_ws(el.text)
                if t:
                    option_texts.append(t)
            if option_texts:
                return " | ".join(option_texts)
        except Exception:
            continue
    return ""

# ================== CARE & CLEANING ==================
def scrape_care_cleaning(driver, w) -> str:
    if not panel_exists(driver, "Care"):
        return ""
    body_el = _find_panel_body(driver, "Care", "Cleaning")
    text = _expand_and_read(driver, body_el)
    if text:
        return text
    for title in ("Care & Cleaning", "Care and Cleaning", "Care & Maintenance"):
        t = scrape_panel_text(driver, w, title)
        if t:
            return t
    return ""

# ================== TEARSHEET LINK ==================
def scrape_tearsheet_link(driver) -> str:
    # ── SPEED: instant DOM check, no wait ──
    try:
        els = driver.find_elements(By.XPATH, "//a[contains(@href,'ProductDetailSheet')]")
        if els:
            href = els[0].get_attribute("href")
            if href:
                return clean_url(href)
    except Exception:
        pass
    try:
        els = driver.find_elements(By.XPATH, "//*[contains(@ng-href,'ProductDetailSheet')]")
        if els:
            href = els[0].get_attribute("ng-href") or els[0].get_attribute("href")
            if href:
                return clean_url(href)
    except Exception:
        pass
    # ── short fallback wait ──
    try:
        el = wait_tear.until(
            EC.presence_of_element_located(
                (By.XPATH, "//a[contains(@href,'ProductDetailSheet')]")
            )
        )
        href = el.get_attribute("href")
        if href:
            return clean_url(href)
    except Exception:
        pass
    return ""

# ================== IMAGE SCRAPER ==================
def get_image_url(driver) -> str:
    # ── SPEED: og:image is fastest ──
    try:
        og = driver.find_element(By.XPATH, "//meta[@property='og:image' or @name='og:image']")
        content = og.get_attribute("content")
        if content:
            return content.strip()
    except Exception:
        pass
    for sel in (
        "img.main-product-image", "img.primary-image", "img.gallery-main-image",
        "img.product-main-image", "div.product-image img",
        "div.product-gallery img.active", "div.carousel img.active",
        "div.carousel img.slick-current", "div.slick-slide.slick-current img", "picture img",
    ):
        try:
            el  = driver.find_element(By.CSS_SELECTOR, sel)
            src = el.get_attribute("src") or el.get_attribute("data-src") or el.get_attribute("srcset")
            if src:
                return src.strip()
        except Exception:
            pass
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
            except Exception:
                continue
    except Exception:
        pass
    return ""

# ================== SEAT CUSHION ==================
def scrape_seat_cushion(driver, w) -> str:
    if not panel_exists(driver, "Seat Cushion"):
        return ""
    try:
        btn = driver.find_element(
            By.XPATH,
            "//div[contains(@class,'panel')]"
            "[.//button[.//*[contains(normalize-space(.),\'Seat Cushion\')]]]"
            "//button"
        )
        driver.execute_script("arguments[0].click();", btn)
        time.sleep(0.3)
    except Exception:
        pass
    try:
        panel_bodies = driver.find_elements(
            By.XPATH,
            "//div[contains(@class,'panel')]"
            "[.//button[.//*[contains(normalize-space(.),\'Seat Cushion\')]]]"
            "//div[contains(@class,'panel-body')]"
        )
        for panel_body in panel_bodies:
            aria = panel_body.get_attribute("aria-hidden") or ""
            if aria.lower() == "true":
                continue
            lis = panel_body.find_elements(By.TAG_NAME, "li")
            parts = [normalize_ws(li.get_attribute("innerText") or li.text) for li in lis]
            parts = [p for p in parts if p]
            if parts:
                return " | ".join(parts)
    except Exception:
        pass
    return scrape_panel_text(driver, w, "Seat Cushion")

# ================== PILLOWS ==================
def scrape_pillows(driver, w) -> tuple:
    back_pillows  = ""
    throw_pillows = ""
    if not panel_exists(driver, "Pillows"):
        return back_pillows, throw_pillows
    try:
        btn = driver.find_element(
            By.XPATH,
            "//div[contains(@class,'panel')]"
            "[.//button[.//*[contains(normalize-space(.),\'Pillows\')]]]"
            "//button"
        )
        driver.execute_script("arguments[0].click();", btn)
        time.sleep(0.3)
    except Exception:
        pass
    try:
        panel_bodies = driver.find_elements(
            By.XPATH,
            "//div[contains(@class,'panel')]"
            "[.//button[.//*[contains(normalize-space(.),\'Pillows\')]]]"
            "//div[contains(@class,'panel-body')]"
        )
        for panel_body in panel_bodies:
            try:
                back_uls = panel_body.find_elements(
                    By.XPATH,
                    ".//ul[li[contains("
                    "translate(normalize-space(text()),"
                    "'abcdefghijklmnopqrstuvwxyz','ABCDEFGHIJKLMNOPQRSTUVWXYZ'),"
                    "'BACK PILLOWS')]]"
                )
                for ul in back_uls:
                    parts = [
                        normalize_ws(li.get_attribute("innerText") or li.text)
                        for li in ul.find_elements(By.TAG_NAME, "li")
                        if "BACK PILLOWS" not in (li.text or "").upper()
                    ]
                    parts = [p for p in parts if p]
                    if parts:
                        back_pillows = " | ".join(parts)
                        break
            except Exception:
                pass
            try:
                throw_uls = panel_body.find_elements(
                    By.XPATH,
                    ".//ul[li[contains("
                    "translate(normalize-space(text()),"
                    "'abcdefghijklmnopqrstuvwxyz','ABCDEFGHIJKLMNOPQRSTUVWXYZ'),"
                    "'THROW PILLOWS')]]"
                )
                for ul in throw_uls:
                    parts = [
                        normalize_ws(li.get_attribute("innerText") or li.text)
                        for li in ul.find_elements(By.TAG_NAME, "li")
                        if "THROW PILLOWS" not in (li.text or "").upper()
                    ]
                    parts = [p for p in parts if p]
                    if parts:
                        throw_pillows = " | ".join(parts)
                        break
            except Exception:
                pass
            if back_pillows or throw_pillows:
                break
    except Exception:
        pass
    return back_pillows, throw_pillows

# ── Title Case columns ──
TITLE_CASE_COLS = [
    "Product Name", "Product Family ID", "Description", "Finish",
    "About This Item", "Options", "Care & Cleaning", "Features", "Pieces Shown",
    "Weight", "Fabric Grade", "Content Details", "Cleaning Code", "COM",
]

_FURNITURE_WORDS = (
    "STOOL", "CHAIR", "BED", "SOFA", "LOVESEAT", "BENCH", "OTTOMAN",
    "TABLE", "DESK", "CABINET", "DRESSER", "CHEST", "HEADBOARD",
    "SECTIONAL", "CHAISE", "CREDENZA", "ETAGERE", "BUFFET", "MIRROR",
    "SIDEBOARD", "NIGHTSTAND",
)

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
            # ── SPEED: wait for first panel to appear instead of fixed sleep ──
            try:
                wait.until(EC.presence_of_element_located(
                    (By.XPATH, "//panel | //div[contains(@class,'panel')]")
                ))
            except Exception:
                time.sleep(1.0)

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
            try:
                weight_el = driver.find_element(
                    By.XPATH, "//div[contains(text(),'Weight')]/following-sibling::div"
                )
                df.at[idx, "Weight"] = normalize_ws(weight_el.text)
            except Exception:
                df.at[idx, "Weight"] = ""

            # ====== IMAGE ======
            try:
                df.at[idx, "Image URL"] = get_image_url(driver)
            except Exception:
                df.at[idx, "Image URL"] = ""

            # ====== PRODUCT FAMILY ID ======
            try:
                name_el = driver.find_element(
                    By.CSS_SELECTOR, "h1.product-name, div.product-title, div.one-up-title"
                )
                df.at[idx, "Product Family ID"] = normalize_ws(name_el.text)
            except Exception:
                df.at[idx, "Product Family ID"] = normalize_ws(str(row.get("Product Name", "")))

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

            # ====== DIMENSIONS ======
            dims = scrape_dimensions_panel_all(driver, wait)
            _pname_upper = str(row.get("Product Name", "")).upper()
            is_fabric = (
                "FABRIC" in _pname_upper
                and not any(fw in _pname_upper for fw in _FURNITURE_WORDS)
            )
            for k, v in dims.items():
                if is_fabric and k in (
                    "Width", "Depth", "Height", "Diameter", "Length",
                    "Seat Width", "Seat Depth", "Seat Height",
                    "Arm Width", "Arm Depth", "Arm Height",
                    "Interior Bed Width", "Interior Bed Depth",
                    "Footboard Height", "Floor To Top Of Slat",
                    "Top Of Slat To Top Of Side Rail", "Between Arms",
                ):
                    df.at[idx, k] = ""
                else:
                    df.at[idx, k] = v

            # ====== COM ======
            df.at[idx, "COM"] = scrape_com_yardage(driver, wait_short)

            # ====== FABRIC DETAILS ======
            fabric_info = scrape_fabric_details(driver, wait_short)
            df.at[idx, "Fabric Grade"]    = fabric_info["Fabric Grade"]
            df.at[idx, "Content Details"] = fabric_info["Content Details"]
            df.at[idx, "Cleaning Code"]   = fabric_info["Cleaning Code"]

            # ====== FABRICS ======
            fabrics_text = scrape_fabrics_panel(driver, wait_short)
            df.at[idx, "Fabrics"] = fabrics_text

            # ====== LEATHERS ======
            leathers_text = scrape_leathers_panel(driver, wait_short)
            df.at[idx, "Leathers"] = leathers_text

            # ====== ABOUT THIS ITEM ======
            about_text = scrape_about_this_item(driver, wait_short)
            df.at[idx, "About This Item"] = about_text

            # ====== OPTIONS ======
            options_text = scrape_options(driver, wait_short)
            df.at[idx, "Options"] = options_text

            # ====== CARE & CLEANING ======
            care_text = scrape_care_cleaning(driver, wait_short)
            df.at[idx, "Care & Cleaning"] = care_text

            # ====== SEAT CUSHION ======
            seat_cushion_text = scrape_seat_cushion(driver, wait_short)
            df.at[idx, "Seat Cushion"] = seat_cushion_text

            # ====== PILLOWS ======
            back_pillows_text, throw_pillows_text = scrape_pillows(driver, wait_short)
            df.at[idx, "Back Pillows"]  = back_pillows_text
            df.at[idx, "Throw Pillows"] = throw_pillows_text

            # ====== TEARSHEET LINK (instant DOM check, no PDF) ======
            tearsheet_url = scrape_tearsheet_link(driver)
            df.at[idx, "Tearsheet Link"] = tearsheet_url

            # ====== Features = Description | Pieces Shown = Options ======
            df.at[idx, "Features"]     = description
            df.at[idx, "Pieces Shown"] = options_text

            # ====== TITLE CASE ======
            for col in TITLE_CASE_COLS:
                if col in df.columns:
                    val = df.at[idx, col]
                    if isinstance(val, str) and val.strip():
                        df.at[idx, col] = to_title_case(val)

            print(
                f"[+] {idx+1}/{len(df)} | {row.get('Product Name', '')} | "
                f"W:{df.at[idx,'Width']} D:{df.at[idx,'Depth']} "
                f"H:{df.at[idx,'Height']} Dia:{df.at[idx,'Diameter']} L:{df.at[idx,'Length']} | "
                f"Desc:{'yes' if description else 'NO'} "
                f"About:{'yes' if about_text else 'NO'} "
                f"Options:{'yes' if options_text else 'NO'} "
                f"Fabrics:{'yes' if fabrics_text else 'NO'} "
                f"Leathers:{'yes' if leathers_text else 'NO'} "
                f"Care:{'yes' if care_text else 'NO'} "
                f"Cushion:{'yes' if seat_cushion_text else 'NO'} "
                f"BackPillows:{'yes' if back_pillows_text else 'NO'} "
                f"ThrowPillows:{'yes' if throw_pillows_text else 'NO'} "
                f"Tearsheet:{'yes' if tearsheet_url else 'NO'} | "
                f"Img:{'yes' if df.at[idx,'Image URL'] else 'NO'}"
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