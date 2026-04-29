import time
import re
import pandas as pd
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import NoSuchElementException, ElementClickInterceptedException

# ================= CONFIG =================
INPUT_FILE = "Arteriors_Bowls_Vases.xlsx"
OUTPUT_FILE = "Arteriors_Bowls_Vases_details.xlsx"
SAVE_BATCH = 5
DELAY = 1.5
HEADLESS = True
WAIT_SECS = 15
MANUFACTURER = "Arteriors"
# ==========================================

# Columns that override original Excel values
OVERRIDE_COLS = {
    "Description", "Finish", "Width", "Depth", "Height",
    "Diameter", "Length", "Weight", "Voltage", "Socket Type",
    "Cord Color", "Cord Length", "Wire Rating",
    "Manufacturer",
}

# Fixed column order at the start of the output
FIXED_COL_ORDER = [
    "Manufacturer",
    "Source",
    "Image URL",
    "Product Name",
    "SKU",
    "Product Family ID",
    "Description",
    "Weight",
    "Width",
    "Depth",
    "Diameter",
    "Length",
    "Height",
]

# =========== SELENIUM SETUP ==============
options = Options()
if HEADLESS:
    options.add_argument("--headless=new")
options.add_argument("--disable-gpu")
options.add_argument("--no-sandbox")
options.add_argument("--disable-dev-shm-usage")
options.add_argument("--window-size=1920,1080")
options.add_argument(
    "--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)
driver = webdriver.Chrome(options=options)
wait = WebDriverWait(driver, WAIT_SECS)


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def click_accordion(label_text):
    """
    Arteriors uses Alpine.js accordions.
    We find the heading <span> whose text matches, then click its parent div.
    """
    try:
        xpath = (
            f"//span[contains(@class,'text-primary-500') and "
            f"normalize-space(text())='{label_text}']"
            f"/ancestor::div[contains(@class,'cursor-pointer')]"
        )
        el = driver.find_element(By.XPATH, xpath)
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
        time.sleep(0.3)
        try:
            el.click()
        except ElementClickInterceptedException:
            driver.execute_script("arguments[0].click();", el)
        time.sleep(1.5)
        return True
    except NoSuchElementException:
        return False


def get_accordion_soup(label_text):
    """
    Returns the BeautifulSoup of the accordion content div for a given label.
    """
    soup = BeautifulSoup(driver.page_source, "html.parser")

    heading_span = soup.find(
        "span",
        class_=lambda c: c and "text-primary-500" in c,
        string=lambda s: s and label_text in s.strip()
    )
    if not heading_span:
        return None

    wrapper = heading_span.find_parent(attrs={"x-data": lambda v: v and "open" in v})
    if not wrapper:
        return None

    content_divs = wrapper.find_all("div", recursive=False)
    if len(content_divs) >= 2:
        return content_divs[-1]

    return None


def parse_label_value_rows(content_div):
    """
    Parses rows like:
      <div class="py-3 px-6 flex justify-between ...">
        <span class="text-secondary-400">Label</span>
        <span class="text-primary-500" x-show="unit === 'inches'">Value</span>
      </div>
    Returns dict of {label: value}
    """
    result = {}
    if not content_div:
        return result

    rows = content_div.find_all("div", class_=lambda c: c and "flex" in c and "justify-between" in c)
    for row in rows:
        spans = row.find_all("span", recursive=False)
        if len(spans) < 2:
            spans = row.find_all("span")

        label_span = None
        value_span = None

        for span in spans:
            cls = " ".join(span.get("class", []))
            # Skip hidden cm spans
            if span.get("style") and "display: none" in span.get("style", ""):
                continue
            if "text-secondary-400" in cls:
                label_span = span
            elif "text-primary-500" in cls and label_span:
                value_span = span

        if label_span and value_span:
            label = label_span.get_text(strip=True)
            value = value_span.get_text(strip=True)
            if label and value:
                result[label] = value

    return result


def clean_weight(weight_str):
    """
    Extract only the numeric part from weight string.
    '5.0 lbs' -> '5.0'
    '12 lbs'  -> '12'
    '5.0'     -> '5.0'
    """
    if not weight_str:
        return None
    m = re.search(r"([\d.]+)", str(weight_str))
    return m.group(1) if m else weight_str


def parse_dimension_string(dim_str, prefix=""):
    """
    Parse dimension strings like:
      "Dia: 15.0 in x H: 24.5 in"
      "W: 19 in x D: 10 in x H: 26 in"
      "L: 30 in x W: 10 in"
      "Seat: W: 17 in x D: 14 in x H: 18 in"
      "Arm: W: 3 in x D: 27 in x H: 21.5 in"

    Mapping:
      W   -> Width
      D   -> Depth
      Dia -> Diameter
      L   -> Length
      H   -> Height

    With prefix="Seat": -> Seat Width, Seat Depth, Seat Height
    With prefix="Arm":  -> Arm Width, Arm Depth, Arm Height
    """
    key_map = {
        "Dia": "Diameter",
        "W": "Width",
        "D": "Depth",
        "L": "Length",
        "H": "Height",
    }
    found = {}
    if not dim_str:
        return found

    pattern = r"\b(Dia|W|D|L|H):\s*([\d.]+)\s*in"
    for m in re.finditer(pattern, dim_str):
        abbr = m.group(1)
        value = m.group(2)
        col = key_map.get(abbr)
        if col:
            if prefix:
                col = f"{prefix} {col}"
            found[col] = value

    return found


def parse_fabric_composition(fabric_str):
    """
    Parse fabric composition strings like:
      "31% Polyester, 20% Cotton, 49% Viscose"

    Returns dict like:
      {"Polyester": "31", "Cotton": "20", "Viscose": "49"}
    """
    found = {}
    if not fabric_str:
        return found

    pattern = r"(\d+)%\s+([A-Za-z\s]+?)(?:,|$)"
    for m in re.finditer(pattern, fabric_str):
        percentage = m.group(1)
        material = m.group(2).strip()
        if material:
            found[material] = percentage

    return found


def extract_all_dynamic_data(app_data):
    """
    From the full Appearance & Dimensions dict, extract:
    1. All known static fields (Color, Material, etc.)
    2. Overall -> Dimension + Width/Depth/Diameter/Length/Height
    3. Dynamic prefixed dimensions: Seat W/D/H, Arm W/D/H, Back W/D/H, etc.
    4. Fabric composition: Polyester/Cotton/Viscose, etc.
    5. Any OTHER label/value pairs not already mapped -> store as-is (dynamic columns)

    Returns:
      static_fields: dict   (known fields)
      extra_fields: dict    (dynamic / extra columns)
    """
    # Known/static labels that map to fixed columns
    STATIC_LABELS = {
        "Color", "Material", "Finish Will Vary", "Environment Suitability",
        "Weight", "Harp Size", "Shade Top", "Shade Side", "Shade Bottom",
        "Finial", "Base", "Overall",
    }

    # Prefixes that indicate sub-dimensions
    DIMENSION_PREFIXES = ["Seat", "Arm", "Back", "Frame", "Cushion", "Leg", "Shelf", "Top", "Bottom"]

    static_fields = {}
    extra_fields = {}

    for label, value in app_data.items():
        if not label or not value:
            continue

        # ── Static known labels ────────────────────────────────────
        if label in STATIC_LABELS:
            static_fields[label] = value
            continue

        # ── Dimension prefix labels (Seat, Arm, etc.) ──────────────
        matched_prefix = None
        for prefix in DIMENSION_PREFIXES:
            if label == prefix or label.startswith(prefix + " ") or label.startswith(prefix + ":"):
                matched_prefix = prefix
                break

        if matched_prefix and isinstance(value, str) and ("in" in value or "x" in value.lower()):
            dims = parse_dimension_string(value, prefix=matched_prefix)
            if dims:
                extra_fields.update(dims)
                continue

        # ── Fabric composition ─────────────────────────────────────
        if isinstance(value, str) and "%" in value and (
            "fabric" in label.lower() or "composition" in label.lower() or "content" in label.lower()
        ):
            fabric_data = parse_fabric_composition(value)
            if fabric_data:
                extra_fields.update(fabric_data)
                continue

        # ── Everything else -> dynamic column as-is ───────────────
        # (e.g. new fields Arteriors adds in future)
        extra_fields[label] = value

    return static_fields, extra_fields


# ─────────────────────────────────────────────────────────────────────────────
# MAIN SCRAPER
# ─────────────────────────────────────────────────────────────────────────────

def scrape_product(url):
    result = {
        "Manufacturer": MANUFACTURER,
        "Description": None,
        "Finish": None,
        # Appearance & Dimensions static fields
        "Color": None,
        "Material": None,
        "Finish Will Vary": None,
        "Environment Suitability": None,
        "Dimension": None,       # raw Overall string
        "Width": None,
        "Depth": None,
        "Diameter": None,
        "Length": None,
        "Height": None,
        "Shade Top": None,
        "Shade Side": None,
        "Shade Bottom": None,
        "Harp Size": None,
        "Weight": None,
        "Finial": None,
        "Base": None,
        # Wiring & Bulbs
        "Maximum Wattage": None,
        "Voltage": None,
        "Socket Type": None,
        "Cord Color": None,
        "Cord Length": None,
        "Wire Rating": None,
        # Returns Policy
        "Returns Policy": None,
        # Warranty
        "Warranty": None,
    }

    # Extra dynamic columns (Seat Width, Arm Depth, Polyester, etc.)
    extra = {}

    try:
        driver.get(url)
        wait.until(EC.presence_of_element_located((By.TAG_NAME, "body")))
        time.sleep(3)

        soup = BeautifulSoup(driver.page_source, "html.parser")
        page_text = soup.get_text(" ", strip=False)

        # ── 1. DESCRIPTION ────────────────────────────────────────────
        desc_heading = soup.find(
            lambda t: t.name in ("h2", "h3", "h4", "strong", "span")
                      and "Product Description" in (t.get_text() or "")
        )
        if desc_heading:
            nxt = desc_heading.find_next(["p", "div"])
            if nxt:
                txt = nxt.get_text(" ", strip=True)
                txt = re.sub(r"(Diameter|Height|Harp Size).*", "", txt).strip()
                if txt:
                    result["Description"] = txt
        if not result["Description"]:
            meta = soup.find("meta", {"name": "description"})
            if meta:
                result["Description"] = meta.get("content", "").strip() or None

        # ── 2. FINISH (hero) ──────────────────────────────────────────
        finish_m = re.search(r"Finish[:\s]+([^\n|]+)", page_text)
        if finish_m:
            result["Finish"] = finish_m.group(1).strip().split("|")[0].strip()

        # ── 3. APPEARANCE & DIMENSIONS ────────────────────────────────
        click_accordion("Appearance & Dimensions")
        app_content = get_accordion_soup("Appearance & Dimensions")
        app_data = parse_label_value_rows(app_content)

        static_fields, extra_fields = extract_all_dynamic_data(app_data)

        # Map static fields
        static_map = {
            "Color": "Color",
            "Material": "Material",
            "Finish Will Vary": "Finish Will Vary",
            "Environment Suitability": "Environment Suitability",
            "Weight": "Weight",
            "Harp Size": "Harp Size",
            "Shade Top": "Shade Top",
            "Shade Side": "Shade Side",
            "Shade Bottom": "Shade Bottom",
            "Finial": "Finial",
            "Base": "Base",
        }
        for label, field in static_map.items():
            if label in static_fields:
                result[field] = static_fields[label]

        # Weight: keep only numeric part (remove "lbs" etc.)
        if result["Weight"]:
            result["Weight"] = clean_weight(result["Weight"])

        # Overall -> Dimension + individual dims
        if "Overall" in static_fields:
            overall_str = static_fields["Overall"]
            result["Dimension"] = overall_str
            dims = parse_dimension_string(overall_str)
            for dim_field, dim_val in dims.items():
                result[dim_field] = dim_val

        # Merge extra dynamic fields
        extra.update(extra_fields)

        # ── 4. WIRING & BULBS ─────────────────────────────────────────
        click_accordion("Wiring & Bulbs")
        wiring_content = get_accordion_soup("Wiring & Bulbs")
        wiring_data = parse_label_value_rows(wiring_content)

        wiring_map = {
            "Maximum Wattage": "Maximum Wattage",
            "Voltage": "Voltage",
            "Socket Type": "Socket Type",
            "Cord Color": "Cord Color",
            "Cord Length": "Cord Length",
            "Wire Rating": "Wire Rating",
        }
        for label, field in wiring_map.items():
            if label in wiring_data:
                result[field] = wiring_data[label]

        # ── 5. COMPLIANCE & CERTIFICATION (fully dynamic) ─────────────
        # Every key → its own column, value → row value
        click_accordion("Compliance & Certification")
        comp_content = get_accordion_soup("Compliance & Certification")
        comp_data = parse_label_value_rows(comp_content)
        for label, value in comp_data.items():
            if label and value:
                extra[label] = value

        # ── 6. TECHNICAL DOCUMENTS ────────────────────────────────────
        # Each document → its own column:
        #   "Tearsheet Link"  → https://...tearsheet...
        #   "Specsheet Link"  → https://...specsheet...
        #   "Assembly Instructions Link" → https://...
        click_accordion("Technical Documents")
        tech_soup = BeautifulSoup(driver.page_source, "html.parser")

        attachments_div = tech_soup.find("div", class_=lambda c: c and "attachments-list" in c)
        if attachments_div:
            for a in attachments_div.find_all("a", href=True):
                # Skip hidden/business-only links (display: none)
                if "display: none" in a.get("style", ""):
                    continue
                span = a.find("span")
                name = span.get_text(strip=True) if span else a.get_text(strip=True)
                href = a["href"].strip()
                if name and href:
                    col_name = f"{name} Link"   # e.g. "Tearsheet Link"
                    extra[col_name] = href

        # ── 7. RETURNS POLICY ─────────────────────────────────────────
        click_accordion("Returns Policy")
        ret_soup = BeautifulSoup(driver.page_source, "html.parser")

        ret_heading = ret_soup.find(
            "span",
            class_=lambda c: c and "text-primary-500" in c,
            string=lambda s: s and "Returns Policy" in s.strip()
        )
        if ret_heading:
            wrapper = ret_heading.find_parent(attrs={"x-data": lambda v: v and "open" in v})
            if wrapper:
                # Try data-liveview-content first, fallback to last child div
                content_div = wrapper.find("div", attrs={"data-liveview-content": True})
                if not content_div:
                    all_divs = wrapper.find_all("div", recursive=False)
                    content_div = all_divs[-1] if len(all_divs) >= 2 else None
                if content_div:
                    paragraphs = content_div.find_all("p")
                    texts = [p.get_text(" ", strip=True) for p in paragraphs if p.get_text(strip=True)]
                    if texts:
                        result["Returns Policy"] = " ".join(texts)
                    else:
                        txt = content_div.get_text(" ", strip=True)
                        result["Returns Policy"] = txt if txt else None

        # ── 8. WARRANTY ───────────────────────────────────────────────
        click_accordion("Warranty")
        war_soup = BeautifulSoup(driver.page_source, "html.parser")

        war_heading = war_soup.find(
            "span",
            class_=lambda c: c and "text-primary-500" in c,
            string=lambda s: s and s.strip() == "Warranty"
        )
        if war_heading:
            wrapper = war_heading.find_parent(attrs={"x-data": lambda v: v and "open" in v})
            if wrapper:
                content_div = wrapper.find("div", attrs={"data-liveview-content": True})
                if not content_div:
                    all_divs = wrapper.find_all("div", recursive=False)
                    content_div = all_divs[-1] if len(all_divs) >= 2 else None
                if content_div:
                    paragraphs = content_div.find_all("p")
                    texts = [p.get_text(" ", strip=True) for p in paragraphs if p.get_text(strip=True)]
                    if texts:
                        result["Warranty"] = " ".join(texts)
                    else:
                        txt = content_div.get_text(" ", strip=True)
                        result["Warranty"] = txt if txt else None

        # ── 9. CLEAN UP ───────────────────────────────────────────────
        for k, v in result.items():
            if isinstance(v, str):
                v = v.strip()
                result[k] = v if v else None
        for k, v in extra.items():
            if isinstance(v, str):
                v = v.strip()
                extra[k] = v if v else None

        # Merge extra into result
        result.update(extra)
        return result

    except Exception as e:
        print(f"   [x] Error scraping {url}: {e}")
        result.update(extra)
        return result


# ─────────────────────────────────────────────────────────────────────────────
# PRODUCT FAMILY ID EXTRACTION
# ─────────────────────────────────────────────────────────────────────────────

def extract_product_family_id(product_name):
    """
    Extract Product Family ID from Product Name.
    Takes everything BEFORE the first occurrence of  -  _  or  .

    Examples:
      "Aulad_Hossain"        -> "Aulad"
      "Montez-Stool-4670"    -> "Montez"
      "Twyla.Ottoman.FOI03"  -> "Twyla"
      "Torcello"             -> "Torcello"   (no separator → full name)
    """
    if not product_name or not isinstance(product_name, str):
        return None
    # Split on first -, _, or .
    m = re.split(r"[-_.]", product_name.strip(), maxsplit=1)
    return m[0].strip() if m[0].strip() else None


# ─────────────────────────────────────────────────────────────────────────────
# COLUMN ORDERING
# ─────────────────────────────────────────────────────────────────────────────

def reorder_columns(df):
    """
    Place FIXED_COL_ORDER columns first (if they exist),
    then all remaining columns in their natural order.
    """
    existing_fixed = [c for c in FIXED_COL_ORDER if c in df.columns]
    remaining = [c for c in df.columns if c not in set(FIXED_COL_ORDER)]
    return df[existing_fixed + remaining]


# ═════════════════════════════════════════════════════════════════════════════
# MAIN
# ═════════════════════════════════════════════════════════════════════════════

def main():
    df = pd.read_excel(INPUT_FILE)

    if "Source" in df.columns:
        url_col = "Source"
    elif "Product URL" in df.columns:
        url_col = "Product URL"
    else:
        raise ValueError("❌ No 'Source' or 'Product URL' column found!")

    # Rename upfront
    df = df.rename(columns={"Family Name ID": "Product Family ID"})

    # ── Derive Product Family ID from Product Name ─────────────────────────
    # Rule: everything before the first  -  _  or  .  in the Product Name
    if "Product Name" in df.columns:
        derived = df["Product Name"].apply(extract_product_family_id)
        if "Product Family ID" not in df.columns:
            df["Product Family ID"] = derived
        else:
            # Override only where currently empty/NaN
            mask = df["Product Family ID"].isna() | (df["Product Family ID"].astype(str).str.strip() == "")
            df.loc[mask, "Product Family ID"] = derived[mask]
        print(f"[✓] Product Family ID derived from Product Name")

    print(f"[✓] URL column : '{url_col}'")
    print(f"[✓] Total rows : {len(df)}")

    all_results = []
    total = len(df)

    for i, url in enumerate(df[url_col]):
        print(f"[{i + 1}/{total}] {url}")
        data = scrape_product(str(url).strip())
        all_results.append(data)

        if (i + 1) % SAVE_BATCH == 0 or i + 1 == total:
            result_df = pd.DataFrame(all_results)
            n = len(result_df)
            orig_slice = df.iloc[:n].reset_index(drop=True).copy()

            # All columns from scraper results
            all_result_cols = set(result_df.columns)

            # Override matching cols
            for col in OVERRIDE_COLS:
                if col in result_df.columns:
                    if col in orig_slice.columns:
                        orig_slice[col] = result_df[col].combine_first(orig_slice[col])
                    else:
                        orig_slice[col] = result_df[col]

            # Add extra/dynamic columns not in OVERRIDE_COLS
            extra_cols = sorted([c for c in all_result_cols if c not in OVERRIDE_COLS])
            for col in extra_cols:
                orig_slice[col] = result_df[col].values

            # Reorder columns
            combined = reorder_columns(orig_slice)
            combined.to_excel(OUTPUT_FILE, index=False)
            print(f"   💾 Saved {n} rows → {OUTPUT_FILE}")

        time.sleep(DELAY)

    print("✅ Done!")


if __name__ == "__main__":
    try:
        main()
    finally:
        driver.quit()