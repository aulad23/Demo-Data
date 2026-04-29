import os
import re
import time
import pandas as pd
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager

# ==== Save/Load from same folder as script ====
script_dir = os.path.dirname(os.path.abspath(__file__))
input_file = os.path.join(script_dir, "alliedmaker_Floor_Lamps.xlsx")
output_file = os.path.join(script_dir, "alliedmaker_Floor_Lamps_details.xlsx")

BASE_URL = "https://www.alliedmaker.com"

# ==== Read Excel ====
df = pd.read_excel(input_file)

# --- Normalize column names (Url → URL) ---
if "Product Url" in df.columns and "Product URL" not in df.columns:
    df.rename(columns={"Product Url": "Product URL"}, inplace=True)
if "Image Url" in df.columns and "Image URL" not in df.columns:
    df.rename(columns={"Image Url": "Image URL"}, inplace=True)

# ==== Fixed columns that must always exist ====
FIXED_COLS = [
    "Product URL",
    "Image URL",
    "Product Name",
    "SKU",
    "Product Family Id",
    "Description",
    "List Price",
    "Weight",
    "Width",
    "Depth",
    "Diameter",
    "Length",
    "Height",
    "Socket Type",
    "Lamping",
    "Cut Sheet",
    "Install Guide",
    "3D Model",
    "2D CAD",
]

for col in FIXED_COLS:
    if col not in df.columns:
        df[col] = ""

# Track all extra (dynamic) columns discovered across all pages
extra_cols_seen = set()

# ==== Setup Chrome (headless) ====
options = Options()
options.add_argument("--headless=new")
options.add_argument("--disable-gpu")
options.add_argument("--no-sandbox")
options.add_argument("--window-size=1920,1080")

driver = webdriver.Chrome(
    service=Service(ChromeDriverManager().install()),
    options=options
)

# ==== Helpers ====

def clean_list_price(raw: str) -> str:
    """
    '$16,100.00  +' → '16,100.00'
    Strips $, trailing +, and extra spaces.
    """
    if not isinstance(raw, str):
        return ""
    price = raw.strip()
    price = price.lstrip("$").strip()   # remove leading $
    price = price.rstrip("+").strip()   # remove trailing +
    return price


def extract_socket_type(lamping: str) -> str:
    """
    Extract socket/base designation from the start of the lamping string.

    Examples:
      'E26 or E27 Screw Base. Type A Lamps'     → 'E26 or E27'
      'E12 or E14 Screw Base. Type G16.5 Lamps' → 'E12 or E14'
      'GU24 Bi-Pin Base. Type T Lamps'           → 'GU24'
      'G8 Bi-Pin Base. Type T Lamps'             → 'G8 Bi-Pin'
      'Integrated Low Voltage LED ...'           → ''  (no discrete socket)
    """
    if not isinstance(lamping, str) or not lamping.strip():
        return ""

    text = lamping.strip()

    # Patterns tried in order — first match wins
    patterns = [
        r'^(E\d+(?:\s+or\s+E\d+)+)',       # E26 or E27,  E12 or E14
        r'^(E\d+)',                          # E26, E12 alone
        r'^(GU\d+)',                         # GU24, GU10
        r'^(G\d+\s+Bi-Pin)',                 # G8 Bi-Pin, G9 Bi-Pin
        r'^(G\d+)',                          # G8, G9 alone
        r'^(MR\d+)',                         # MR16
        r'^(PAR\d+)',                        # PAR30, PAR38
        r'^(BR\d+)',                         # BR30
        r'^(T\d+)',                          # T4
        r'^(R\d+)',                          # R20
    ]

    for pattern in patterns:
        m = re.match(pattern, text, re.IGNORECASE)
        if m:
            return m.group(1).strip()

    return ""  # Integrated LED or unknown — no discrete socket


def scroll_page_fully(driver):
    """Scroll down in steps to trigger lazy-loaded JS, then back to top."""
    total_height = driver.execute_script("return document.body.scrollHeight")
    step = 400
    current = 0
    while current < total_height:
        driver.execute_script(f"window.scrollTo(0, {current});")
        time.sleep(0.2)
        current += step
    driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
    time.sleep(1)
    driver.execute_script("window.scrollTo(0, 0);")
    time.sleep(0.5)


def wait_for_real_links(driver, timeout=12):
    """Wait until at least one <a> inside li.features-buttons has a real href."""
    try:
        WebDriverWait(driver, timeout).until(
            lambda d: any(
                (a.get_attribute("href") or "").strip() not in ("", BASE_URL + "/", BASE_URL)
                for a in d.find_elements(By.CSS_SELECTOR, "li.features-buttons a")
            )
        )
    except Exception:
        pass


def extract_dimension_values(dim_text: str):
    dims = {"Width": "", "Depth": "", "Diameter": "", "Height": "", "Length": ""}
    if not dim_text:
        return dims

    text = dim_text.replace("\u2033", '"').replace("\u2019", "'")
    parts = re.split(r'[x,]', text)

    def extract_number(part):
        match = re.search(r'([\d\.]+)', part)
        return match.group(1) if match else ""

    for part in parts:
        part = part.strip()
        if re.search(r'\bDIA\b', part, re.IGNORECASE):
            dims["Diameter"] = extract_number(part)
        elif re.search(r'\bW\b', part, re.IGNORECASE):
            dims["Width"] = extract_number(part)
        elif re.search(r'\bH\b', part, re.IGNORECASE):
            dims["Height"] = extract_number(part)
        elif re.search(r'\bL\b', part, re.IGNORECASE):
            dims["Length"] = extract_number(part)
        elif re.search(r'\bD\b', part, re.IGNORECASE):
            dims["Depth"] = extract_number(part)

    return dims


def extract_weight_number(text: str) -> str:
    if not isinstance(text, str):
        return ""
    m = re.search(r'([\d\.]+)', text)
    return m.group(1) if m else text.strip()


# Link names that identify the correct features-buttons <li>
FEATURE_LINK_NAMES = {"cut sheet", "cutsheet", "install", "3d", "3 d", "2d", "cad"}

def is_feature_li(li_tag) -> bool:
    """Return True if this <li> contains Cut Sheet / Install / 3D / 2D links."""
    for a in li_tag.find_all("a"):
        name = a.get_text(strip=True).lower().replace("-", " ").replace("_", " ")
        for keyword in FEATURE_LINK_NAMES:
            if keyword in name:
                return True
    return False


def extract_feature_links(soup) -> dict:
    """
    Extract Cut Sheet, Install Guide, 3D Model, 2D CAD from the correct
    <li class="features-buttons"> (page may have multiple such <li> elements
    for bulb info — we skip those and pick the one with document links).
    """
    result = {
        "Cut Sheet": "",
        "Install Guide": "",
        "3D Model": "",
        "2D CAD": "",
    }

    all_feature_lis = soup.find_all("li", class_="features-buttons")
    if not all_feature_lis:
        return result

    target_li = None
    for li in all_feature_lis:
        if is_feature_li(li):
            target_li = li
            break

    if not target_li:
        return result

    for a_tag in target_li.find_all("a"):
        href      = (a_tag.get("href")      or "").strip()
        data_href = (a_tag.get("data-href") or "").strip()
        name      = a_tag.get_text(strip=True)

        if not name:
            continue

        link = href or data_href

        if link and link.startswith("/"):
            link = BASE_URL + link

        name_lower = name.lower().replace("-", " ").replace("_", " ")

        if "cut sheet" in name_lower or "cutsheet" in name_lower:
            result["Cut Sheet"] = link
        elif "install" in name_lower:
            result["Install Guide"] = link
        elif "3d" in name_lower or "3 d" in name_lower:
            result["3D Model"] = link
        elif "2d" in name_lower or "cad" in name_lower:
            result["2D CAD"] = link

    return result


def save_with_order(df: pd.DataFrame, path: str):
    extra_cols = [c for c in df.columns if c not in FIXED_COLS]
    ordered = FIXED_COLS + sorted(extra_cols)
    for c in ordered:
        if c not in df.columns:
            df[c] = ""
    df[ordered].to_excel(path, index=False)


# ==== Start Scraping ====
for i, row in df.iterrows():
    url = row.get("Product URL")

    if not isinstance(url, str) or not url.startswith("http"):
        continue

    try:
        driver.get(url)

        # Step 1: Wait for features-buttons to appear in DOM
        try:
            WebDriverWait(driver, 10).until(
                EC.presence_of_element_located((By.CSS_SELECTOR, "li.features-buttons"))
            )
        except Exception:
            time.sleep(3)

        # Step 2: Scroll to trigger lazy-loaded JS content
        scroll_page_fully(driver)

        # Step 3: Wait until real href links appear
        wait_for_real_links(driver, timeout=12)

        # Step 4: Parse final rendered HTML
        soup = BeautifulSoup(driver.page_source, "html.parser")

        # ---- Description ----
        desc_p = ""
        desc_block = soup.find("div", class_="product-detail-text")
        if desc_block:
            p_tag = desc_block.find("p")
            if p_tag:
                desc_p = p_tag.get_text(strip=True)
        df.at[i, "Description"] = desc_p

        # ---- SKU ----
        sku = ""
        sku_div = soup.find("div", class_="sku-spec")
        if sku_div:
            h4_tag = sku_div.find("h4")
            if h4_tag:
                sku = h4_tag.get_text(strip=True)

        # ---- List Price (cleaned: no $ or +) ----
        list_price = ""
        price_span = soup.find(
            "span",
            class_="product-views-price-lead",
            attrs={"itemprop": "price"}
        )
        if price_span:
            list_price = clean_list_price(price_span.get_text(strip=True))

        # ---- Feature Links ----
        feature_links = extract_feature_links(soup)
        df.at[i, "Cut Sheet"]     = feature_links["Cut Sheet"]
        df.at[i, "Install Guide"] = feature_links["Install Guide"]
        df.at[i, "3D Model"]      = feature_links["3D Model"]
        df.at[i, "2D CAD"]        = feature_links["2D CAD"]

        # ---- Specs: Fixed + Extra (Dynamic) ----
        weight   = ""
        dim_text = ""
        lamping  = ""
        dims     = {"Width": "", "Depth": "", "Diameter": "", "Length": "", "Height": ""}
        extra_data = {}

        spec_lists = soup.find_all("ul", class_="product-details-text-specs")
        for ul in spec_lists:
            for li in ul.find_all("li"):
                label_tag = li.find("h4")
                value_tag = li.find("p")
                if not label_tag or not value_tag:
                    continue

                label       = label_tag.get_text(strip=True)
                value       = value_tag.get_text(strip=True)
                label_upper = label.upper()

                if "WEIGHT" in label_upper:
                    weight = extract_weight_number(value)
                elif "DIMENSIONS" in label_upper:
                    dim_text = value.strip()
                    dims = extract_dimension_values(dim_text)
                elif "LAMPING" in label_upper:
                    lamping = value.strip()
                else:
                    col_name = label.strip().title()
                    extra_data[col_name] = value.strip()
                    extra_cols_seen.add(col_name)
                    if col_name not in df.columns:
                        df[col_name] = ""

        # ---- Socket Type (extracted from Lamping) ----
        socket_type = extract_socket_type(lamping)

        # ---- Product Family Id ----
        product_name = row.get("Product Name", "")
        df.at[i, "Product Family Id"] = product_name

        # ---- Save fixed fields ----
        df.at[i, "Weight"]      = weight
        df.at[i, "Width"]       = dims["Width"]
        df.at[i, "Depth"]       = dims["Depth"]
        df.at[i, "Diameter"]    = dims["Diameter"]
        df.at[i, "Height"]      = dims["Height"]
        df.at[i, "Length"]      = dims["Length"]
        df.at[i, "SKU"]         = sku
        df.at[i, "List Price"]  = list_price
        df.at[i, "Socket Type"] = socket_type
        df.at[i, "Lamping"]     = lamping

        # ---- Save extra (dynamic) fields ----
        for col_name, val in extra_data.items():
            df.at[i, col_name] = val

        # ---- Console log ----
        print(f"[{i+1}/{len(df)}] ✅ {product_name}")
        print(f"   URL        : {url}")
        print(f"   Dimensions : {dim_text}")
        print(f"   W:{dims['Width']} | D:{dims['Depth']} | Dia:{dims['Diameter']} | L:{dims['Length']} | H:{dims['Height']} | Wt:{weight}")
        print(f"   SKU:{sku} | Price:{list_price}")
        print(f"   Socket     : {socket_type or '(integrated/none)'}")
        print(f"   Lamping    : {lamping}")
        print(f"   Cut Sheet  : {feature_links['Cut Sheet'] or '(not on website)'}")
        print(f"   Install    : {feature_links['Install Guide'] or '(not on website)'}")
        print(f"   3D Model   : {feature_links['3D Model'] or '(not on website)'}")
        print(f"   2D CAD     : {feature_links['2D CAD'] or '(not on website)'}")
        if extra_data:
            print(f"   Extra specs: {extra_data}")

        # Auto-save every 5 rows
        if (i + 1) % 5 == 0 or (i + 1) == len(df):
            save_with_order(df, output_file)
            print(f"💾 Saved up to row {i+1}")

    except Exception as e:
        print(f"[{i+1}] ❌ Error: {e}")

driver.quit()
save_with_order(df, output_file)
print(f"\n✅ Done! Saved to:\n{output_file}")
if extra_cols_seen:
    print(f"\n📋 Extra dynamic columns: {sorted(extra_cols_seen)}")