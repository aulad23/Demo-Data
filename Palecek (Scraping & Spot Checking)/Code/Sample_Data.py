import os
import re
import time
import pandas as pd
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# ═══════════════════════════════════════════════════════════════════════════
#  CONFIG
# ═══════════════════════════════════════════════════════════════════════════
INPUT_XLSX    = "palecek_Wall_Decor.xlsx"
OUTPUT_XLSX   = "palecek_Wall_Decor_Final.xlsx"
UNMATCHED_LOG = "unmatched_labels.txt"
WAIT_TIMEOUT  = 25
PAGE_PAUSE    = 1.5
TAB_PAUSE     = 0.8
FINISH_PAUSE  = 2.5

# ═══════════════════════════════════════════════════════════════════════════
#  FIXED COLUMNS
# ═══════════════════════════════════════════════════════════════════════════
FIXED_COLUMNS = [
    "Product URL",
    "Image URL",
    "Product Name",
    "Product Family Id",
    "SKU",
    "Description",
    "Width",
    "Depth",
    "Diameter",
    "Height",
    "Finish",
    "Shade Detail",
    "Canopy Finish",
    "Chain Length",
    "Adjustable Length - Max",
    "Socket Qty",
    "Socket Type",
    "Bulb Type",
    "Bulb Wattage",
    "Voltage",
    "Cord Length",
    "Cord Color",
    "Cushion",
    "Seat",
    "Selected Option - Shade",
    "Selected Option - Base",
    "Selected Option - Fabric",
    "Selected Option - Cushion",
    "Base Finish",
    "Base Dimensions",
    "Shade Dimensions",
    "Canopy Dimensions",
    "Chain Finish",
    "Adjustable Length - Min",
    "Switch Type",
    "Switch Location",
    "Wiring",
    "Certification",
    "LED Bulb Compatible",
    "Sloped Ceiling Compatible",
    "Dimmer Switch Compatible",
    "Box 1 Size - Length",
    "Box 1 Size - Width",
    "Box 1 Size - Height",
    "Box 1 Weight - In Box",
    "Box 1 Weight - Out Of Box",
    "Box 2 Size - Length",
    "Box 2 Size - Width",
    "Box 2 Size - Height",
    "Box 2 Weight - In Box",
    "Box 2 Weight - Out Of Box",
    "Box 3 Size - Length",
    "Box 3 Size - Width",
    "Box 3 Size - Height",
    "Box 3 Weight - In Box",
    "Box 3 Weight - Out Of Box",
    "Delivery Method",
    "Lead Time",
    "Tearsheet Link",
    "Install Guide",
    "Config",
    "Customers Own Material",
    "Customized In The USA",
    "Fabric Selection Required",
    "Hospitality Grade",
    "Truck Ship Only",
    "Collection",
    "Fabric",
]

SKIP_LABELS = {
    "sku", "overall dimensions", "product description",
    "customers own material", "customized in the usa",
    "fabric selection required", "hospitality grade", "truck ship only",
}

SHIPPING_CANONICAL = {c.lower(): c for c in [
    "Box 1 Size - Length", "Box 1 Size - Width", "Box 1 Size - Height",
    "Box 1 Weight - In Box", "Box 1 Weight - Out Of Box",
    "Box 2 Size - Length", "Box 2 Size - Width", "Box 2 Size - Height",
    "Box 2 Weight - In Box", "Box 2 Weight - Out Of Box",
    "Box 3 Size - Length", "Box 3 Size - Width", "Box 3 Size - Height",
    "Box 3 Weight - In Box", "Box 3 Weight - Out Of Box",
    "Delivery Method",
]}
SHIPPING_KNOWN = list(SHIPPING_CANONICAL.keys())

# ── Tab name (lowercase) → Excel column name ───────────────────────────────
TAB_COLUMN_MAP = {
    "finish":           "Finish",
    "base selection":   "Base Finish",
    "base finish":      "Base Finish",
    "top selection":    "Top Selection",
    "fabric":           "Fabric",
    "fabric selection": "Fabric",
    "shade":            "Shade Detail",
    "cushion":          "Cushion",
}


# ═══════════════════════════════════════════════════════════════════════════
#  PRODUCT FAMILY ID
# ═══════════════════════════════════════════════════════════════════════════
def derive_product_family_id(product_name: str) -> str:
    if not product_name:
        return ""
    m = re.search(r'\s*[,#]\s*|\s+-\s+', product_name)
    if m:
        return product_name[:m.start()].strip()
    return product_name.strip()


# ═══════════════════════════════════════════════════════════════════════════
#  DRIVER
# ═══════════════════════════════════════════════════════════════════════════
def connect_driver():
    opts = Options()
    opts.add_argument("--start-maximized")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--disable-infobars")
    opts.add_argument("--disable-extensions")
    service = Service(r"C:\chromedriver-win64\chromedriver.exe")
    return webdriver.Chrome(service=service, options=opts)


# ═══════════════════════════════════════════════════════════════════════════
#  LOW-LEVEL HELPERS
# ═══════════════════════════════════════════════════════════════════════════
def clean_quotes(s):
    if not s:
        return s
    return (s.replace('\u201c', '"').replace('\u201d', '"')
             .replace('\u2032', "'").replace('\u2019', "'"))


def parse_label_value(p_el):
    try:
        label = p_el.find_element(
            By.CSS_SELECTOR, "span.additionalSpecRepeaterAttributeName"
        ).text.strip().rstrip(":")
    except Exception:
        return None, None
    value = p_el.text.strip()
    value = re.sub(rf'^{re.escape(label)}\s*:\s*', '', value, flags=re.IGNORECASE).strip()
    return label, value


def safe_set(df, row_i, col, value):
    if not value:
        return
    if col not in df.columns:
        df[col] = ""
    if df[col].dtype != object:
        df[col] = df[col].astype(object)
    df.at[row_i, col] = value


def ensure_columns(df, cols):
    for c in cols:
        if c not in df.columns:
            df[c] = ""
        elif df[c].dtype != object:
            df[c] = df[c].astype(object)
    return df


def get_tab_text_js(driver, anchor_el):
    """
    <a> element এর direct text node পাও — span badge বাদ দিয়ে।
    "Top Selection<span>1</span>"  →  "Top Selection"
    """
    txt = driver.execute_script("""
        var el = arguments[0];
        var text = '';
        for (var i = 0; i < el.childNodes.length; i++) {
            if (el.childNodes[i].nodeType === 3) {
                text += el.childNodes[i].textContent;
            }
        }
        return text.trim();
    """, anchor_el)
    return (txt or "").strip()


# ═══════════════════════════════════════════════════════════════════════════
#  DIMENSION PARSING
# ═══════════════════════════════════════════════════════════════════════════
def extract_dimensions(text):
    res = {"Width": "", "Depth": "", "Height": "", "Diameter": ""}
    if not text:
        return res
    t = clean_quotes(text)
    num = r'(\d+(?:\.\d+)?(?:\s*\d+/\d+)?)'
    patterns = {
        "Width":    rf'{num}\s*(?:["\u201d]|in)?\s*[Ww]\b',
        "Depth":    rf'{num}\s*(?:["\u201d]|in)?\s*(?:L\b|D\b|DP\b)',
        "Height":   rf'{num}\s*(?:["\u201d]|in)?\s*[Hh]\b',
        "Diameter": rf'{num}\s*(?:["\u201d]|in)?\s*(?:Dia\.?|Diameter)\b',
    }
    for key, pat in patterns.items():
        m = re.search(pat, t, flags=re.IGNORECASE)
        if m:
            val = m.group(1).strip()
            res[key] = val if val.endswith('"') else val + '"'
    return res


def get_dimensions_text(driver):
    try:
        p = driver.find_element(By.CSS_SELECTOR, "div#prod-desc-dim-container p.prod-desc-dim")
        t = clean_quotes(p.text.strip())
        return re.sub(r'^\s*Overall\s+Dimensions\s*:\s*', '', t, flags=re.IGNORECASE).strip()
    except Exception:
        return ""


# ═══════════════════════════════════════════════════════════════════════════
#  PAGE-LEVEL EXTRACTORS
# ═══════════════════════════════════════════════════════════════════════════
def get_sku(driver):
    try:
        for p in driver.find_elements(
            By.CSS_SELECTOR, "div#item-info-short-description p.prod-desc-sku"
        ):
            m = re.search(r'SKU\s*:\s*(.+)', p.text, flags=re.IGNORECASE)
            if m:
                return m.group(1).strip()
    except Exception:
        pass
    return ""


def get_product_name(driver):
    try:
        el = driver.find_element(By.CSS_SELECTOR, "h1.product-name, h1.item-name, h1")
        return el.text.strip()
    except Exception:
        pass
    return ""


def get_image_url(driver):
    selectors = [
        "div.main-product-image img",
        "img#main-product-img",
        "img.primary-image",
        "div.product-image img",
        "img.product-img",
    ]
    for sel in selectors:
        try:
            el = driver.find_element(By.CSS_SELECTOR, sel)
            src = el.get_attribute("src") or el.get_attribute("data-src") or ""
            if src and src.startswith("http"):
                return src
        except Exception:
            pass
    return ""


def get_collection(driver):
    try:
        el = driver.find_element(By.CSS_SELECTOR, "#ViewAllItemsWithinCollection")
        m = re.search(r'items in the (.+?) collection', el.text, flags=re.IGNORECASE)
        if m:
            return m.group(1).strip()
    except Exception:
        pass
    return ""


def get_description(driver):
    try:
        desc_div = driver.find_element(By.CSS_SELECTOR, "div#item-info-short-description")
    except Exception:
        return ""
    for p in desc_div.find_elements(By.CSS_SELECTOR, "p"):
        lbl, val = parse_label_value(p)
        if lbl and "product description" in lbl.lower() and val:
            return val
    chunks = []
    skip = {"sku", "overall dimensions"}
    for p in desc_div.find_elements(By.CSS_SELECTOR, "p"):
        lbl, val = parse_label_value(p)
        if lbl:
            if lbl.lower() in skip:
                continue
            if val:
                chunks.append(val)
        else:
            txt = p.text.strip()
            if txt and "view all" not in txt.lower() and not txt.startswith("http"):
                chunks.append(txt)
    return " ".join(chunks).strip()


# ═══════════════════════════════════════════════════════════════════════════
#  OPTION LABELS COLLECTOR
# ═══════════════════════════════════════════════════════════════════════════
def _collect_option_labels(driver):
    labels = []
    items  = []

    for sel in [
        "ul#coversList li",
        "ul.coversList li",
        "div#ItemCustomization_OptionCoverSelector_CoverBrowser_CoverBrowserUpdatePanel ul li",
    ]:
        try:
            found = driver.find_elements(By.CSS_SELECTOR, sel)
            if found:
                items = found
                break
        except Exception:
            continue

    seen = set()
    for li in items:
        txt = ""

        try:
            anchors = li.find_elements(By.CSS_SELECTOR, "span a")
            for a in anchors:
                cls = a.get_attribute("class") or ""
                if "open-swatch" in cls:
                    continue
                txt = driver.execute_script(
                    "return arguments[0].textContent;", a
                ).strip()
                if txt:
                    break
        except Exception:
            pass

        if not txt:
            try:
                img = li.find_element(By.CSS_SELECTOR, "img")
                txt = (
                    img.get_attribute("alt") or
                    img.get_attribute("title") or ""
                ).strip()
            except Exception:
                pass

        if txt and txt not in seen:
            labels.append(txt)
            seen.add(txt)

    return labels


# ═══════════════════════════════════════════════════════════════════════════
#  DYNAMIC MULTI-TAB CUSTOMIZATION SCRAPER
# ═══════════════════════════════════════════════════════════════════════════
def _tab_to_column(tab_name: str) -> str:
    """Tab name → Excel column name."""
    ll = tab_name.lower().strip()
    return TAB_COLUMN_MAP.get(ll, tab_name.strip().title())


def get_all_customization_options(driver, wait):
    """
    ul.customize-choice-tabs এর সব tab detect করে।
    প্রতিটা click করে options collect করে।

    Returns:
        dict { excel_column_name : "opt1, opt2, ..." }
    """
    result = {}

    tab_lis = driver.find_elements(
        By.CSS_SELECTOR, "ul.customize-choice-tabs > li"
    )
    if not tab_lis:
        print("      ⚠️  No customize tabs found")
        return result

    print(f"      🔍 Found {len(tab_lis)} customize tab(s)")

    for idx, li in enumerate(tab_lis):
        try:
            try:
                a_el = li.find_element(By.CSS_SELECTOR, "a")
            except Exception:
                continue

            tab_name = get_tab_text_js(driver, a_el)

            if not tab_name:
                cls = li.get_attribute("class") or ""
                m = re.search(r'CustomizeFilterList(\w+)', cls)
                tab_name = (
                    re.sub(r'([A-Z])', r' \1', m.group(1)).strip()
                    if m else f"Option {idx+1}"
                )

            print(f"      📌 Tab [{idx+1}]: '{tab_name}'")

            if idx == 0:
                pre_items = driver.find_elements(
                    By.CSS_SELECTOR, "ul#coversList li, ul.coversList li"
                )
                if pre_items:
                    labels = _collect_option_labels(driver)
                    if labels:
                        col = _tab_to_column(tab_name)
                        result[col] = ", ".join(labels)
                        print(f"         ✅ {len(labels)} options (DOM, no click) → '{col}'")
                        continue

            driver.execute_script("arguments[0].scrollIntoView(true);", a_el)
            driver.execute_script("arguments[0].click();", a_el)

            loaded = False
            for sel in ["ul#coversList li", "ul.coversList li"]:
                try:
                    wait.until(EC.presence_of_element_located(
                        (By.CSS_SELECTOR, sel)
                    ))
                    loaded = True
                    break
                except Exception:
                    continue

            time.sleep(FINISH_PAUSE)

            if not loaded:
                post = driver.find_elements(
                    By.CSS_SELECTOR, "ul#coversList li, ul.coversList li"
                )
                if not post:
                    print(f"         ⚠️  Panel did not load for '{tab_name}'")
                    continue

            labels = _collect_option_labels(driver)
            if labels:
                col = _tab_to_column(tab_name)
                result[col] = ", ".join(labels)
                print(f"         ✅ {len(labels)} options → '{col}'")
            else:
                print(f"         ⚠️  No labels found for '{tab_name}'")

        except Exception as exc:
            print(f"         ⚠️  Tab [{idx+1}] error: {exc}")
            continue

    return result


# ═══════════════════════════════════════════════════════════════════════════
#  SELECTED OPTIONS PANEL
# ═══════════════════════════════════════════════════════════════════════════
def get_selected_options(driver):
    col_dict, raw_dict = {}, {}
    try:
        panel = driver.find_element(By.CSS_SELECTOR, "#UsedCoversListPanel #selected-options")
        for li in panel.find_elements(By.CSS_SELECTOR, "li"):
            try:
                lbl_raw = li.find_element(
                    By.CSS_SELECTOR, "span:first-child"
                ).text.strip().rstrip(":")
            except Exception:
                continue
            avail = ""
            try:
                avail = li.find_element(
                    By.CSS_SELECTOR, "span.selected-item-availability"
                ).text.strip()
            except Exception:
                pass
            val = li.text.strip()
            val = re.sub(rf'^{re.escape(lbl_raw)}\s*:?\s*', '', val, flags=re.IGNORECASE).strip()
            if avail:
                val = val.replace(avail, "").strip()
            raw_dict[lbl_raw] = val
            col_dict[f"Selected Option - {lbl_raw.strip().title()}"] = val
    except Exception:
        pass
    return col_dict, raw_dict


def get_legend_icons(driver):
    result = {}
    try:
        for p in driver.find_elements(By.CSS_SELECTOR, "div.legend-icon p.iicon"):
            lbl, val = parse_label_value(p)
            if lbl and val:
                result[lbl] = val
    except Exception:
        pass
    return result


def get_config(driver):
    try:
        el = driver.find_element(By.CSS_SELECTOR, "div.photo-comments")
        m = re.search(r'CONFIG\s*:\s*(.+)', el.text, flags=re.IGNORECASE)
        if m:
            return m.group(1).strip()
    except Exception:
        pass
    return ""


def get_tearsheet_link(driver):
    tearsheet = ""
    install_guide = ""

    try:
        el = driver.find_element(By.CSS_SELECTOR, "a[id*='lnkPrinterLink']")
        href = el.get_attribute("href") or ""
        if href and "javascript" not in href and href != "#select-price":
            tearsheet = href
    except Exception:
        pass

    try:
        cta_links = driver.find_elements(By.CSS_SELECTOR, "div#tearsheet-cta a")
        for a in cta_links:
            href = a.get_attribute("href") or ""
            title = (a.get_attribute("title") or "").lower()
            txt   = a.text.strip().lower()
            if not href or href == "#select-price" or href.startswith("javascript"):
                continue
            if ".pdf" in href.lower() or "install" in title or "install" in txt:
                install_guide = href
            elif "tearsheet" in href.lower() or "tearsheet" in txt or "print" in href.lower():
                if not tearsheet:
                    tearsheet = href
    except Exception:
        pass

    if not tearsheet:
        try:
            el = driver.find_element(By.CSS_SELECTOR, "a[href*='printtearsheet']")
            href = el.get_attribute("href") or ""
            if href:
                tearsheet = href
        except Exception:
            pass

    return tearsheet, install_guide


def get_lead_time(driver):
    selectors = [
        "[id*='LeadTimeNotification']",
        "[id*='leadtime']",
        "[id*='LeadTime']",
        "[class*='lead-time']",
        "[class*='leadtime']",
        "span.lead-time",
        "div.lead-time",
        "p.lead-time",
    ]
    for sel in selectors:
        try:
            for el in driver.find_elements(By.CSS_SELECTOR, sel):
                txt = el.text.strip()
                if txt:
                    return txt
        except Exception:
            pass
    try:
        body = driver.find_element(By.TAG_NAME, "body").text
        m = re.search(
            r'(?:lead\s*time|est\.?\s+ship)[:\s]+([^\n]{3,120})',
            body, flags=re.IGNORECASE
        )
        if m:
            return m.group(1).strip()
    except Exception:
        pass
    return ""


# ═══════════════════════════════════════════════════════════════════════════
#  TAB HELPERS (ProductSpecifications / Shipping)
# ═══════════════════════════════════════════════════════════════════════════
def click_tab(driver, wait, tab_class):
    try:
        tab = driver.find_element(
            By.CSS_SELECTOR, f"p.product-tab-heading[data-tab-class='{tab_class}']"
        )
        driver.execute_script("arguments[0].click();", tab)
        wait.until(EC.presence_of_element_located(
            (By.CSS_SELECTOR, f"div.tab-content[data-tab-class='{tab_class}']")
        ))
        time.sleep(TAB_PAUSE)
        return True
    except Exception:
        return False


def extract_tab_data(driver, tab_class):
    data = {}
    try:
        container = driver.find_element(
            By.CSS_SELECTOR, f"div.tab-content[data-tab-class='{tab_class}']"
        )
        for p in container.find_elements(By.CSS_SELECTOR, "p"):
            lbl, val = parse_label_value(p)
            if lbl and val:
                data[lbl] = val
    except Exception:
        pass
    return data


# ═══════════════════════════════════════════════════════════════════════════
#  COLUMN MATCHING
# ═══════════════════════════════════════════════════════════════════════════
_FIXED_LOWER = {c.lower(): c for c in FIXED_COLUMNS}

_SPEC_OVERRIDES = {
    "shade detail":              "Shade Detail",
    "shade dimension":           "Shade Dimensions",
    "base dimension":            "Base Dimensions",
    "base finish":               "Base Finish",
    "canopy dimension":          "Canopy Dimensions",
    "canopy finish":             "Canopy Finish",
    "chain length":              "Chain Length",
    "chain finish":              "Chain Finish",
    "adjustable length":         None,
    "socket qty":                "Socket Qty",
    "socket type":               "Socket Type",
    "switch type":               "Switch Type",
    "switch location":           "Switch Location",
    "bulb type":                 "Bulb Type",
    "bulb wattage":              "Bulb Wattage",
    "cord length":               "Cord Length",
    "cord color":                "Cord Color",
    "voltage":                   "Voltage",
    "wiring":                    "Wiring",
    "certification":             "Certification",
    "led bulb compatible":       "LED Bulb Compatible",
    "sloped ceiling compatible": "Sloped Ceiling Compatible",
    "dimmer switch compatible":  "Dimmer Switch Compatible",
    "lead time notification":    "Lead Time",
    "default configuration":     "Config",
    "paintable in palecek finish": "Finish",
}


def match_spec_column(label):
    ll = label.lower().strip()
    if ll in _FIXED_LOWER:
        return _FIXED_LOWER[ll]
    for key in sorted(_SPEC_OVERRIDES, key=len, reverse=True):
        if key in ll:
            col = _SPEC_OVERRIDES[key]
            if col:
                return col
            return "Adjustable Length - Min" if "min" in ll else "Adjustable Length - Max"
    if ll.startswith("seat"):
        return "Seat"
    for fixed_lower, fixed_canon in _FIXED_LOWER.items():
        if fixed_lower and (fixed_lower in ll or ll in fixed_lower):
            return fixed_canon
    return None


def match_shipping_column(label):
    ll = label.lower().strip()
    if ll in SHIPPING_CANONICAL:
        return SHIPPING_CANONICAL[ll]
    for known in SHIPPING_KNOWN:
        if known in ll or ll in known:
            return SHIPPING_CANONICAL.get(known, label)
    return None


# ═══════════════════════════════════════════════════════════════════════════
#  MAIN
# ═══════════════════════════════════════════════════════════════════════════
def main():
    if not os.path.exists(INPUT_XLSX):
        print(f"❌  Input file not found: {INPUT_XLSX}")
        return

    df = pd.read_excel(INPUT_XLSX)
    if "Product URL" not in df.columns:
        raise RuntimeError("Input Excel must have a 'Product URL' column.")

    df    = ensure_columns(df, FIXED_COLUMNS)
    urls  = [u for u in df["Product URL"].astype(str).tolist() if u and u.lower() != "nan"]
    total = len(urls)

    driver = connect_driver()
    wait   = WebDriverWait(driver, WAIT_TIMEOUT)

    open(UNMATCHED_LOG, "w", encoding="utf-8").close()

    for idx, url in enumerate(urls, start=1):
        try:
            driver.get(url)
            wait.until(EC.any_of(
                EC.presence_of_element_located(
                    (By.CSS_SELECTOR, "div#item-info-short-description")),
                EC.presence_of_element_located(
                    (By.CSS_SELECTOR, "div.product-tabs")),
            ))
            time.sleep(PAGE_PAUSE)

            rows = df.index[df["Product URL"] == url].tolist()
            if not rows:
                print(f"[{idx}/{total}] ⚠️  URL not in sheet: {url}")
                continue
            i = rows[0]

            # 1. Image URL
            safe_set(df, i, "Image URL", get_image_url(driver))

            # 2. Product Name + Product Family Id
            product_name = get_product_name(driver)
            safe_set(df, i, "Product Name",      product_name)
            safe_set(df, i, "Product Family Id", derive_product_family_id(product_name))

            # 3. SKU
            safe_set(df, i, "SKU", get_sku(driver))

            # 4. Description
            safe_set(df, i, "Description", get_description(driver))

            # 5. Dimensions
            for k, v in extract_dimensions(get_dimensions_text(driver)).items():
                safe_set(df, i, k, v)

            # 6. ALL Customization tabs
            custom_opts = get_all_customization_options(driver, wait)
            total_options = sum(
                len(v.split(",")) for v in custom_opts.values() if v
            )
            for col_name, val in custom_opts.items():
                safe_set(df, i, col_name, val)

            # 7. Collection
            safe_set(df, i, "Collection", get_collection(driver))

            # 8. Meta
            safe_set(df, i, "Config",    get_config(driver))
            tearsheet_url, install_url = get_tearsheet_link(driver)
            safe_set(df, i, "Tearsheet Link", tearsheet_url)
            safe_set(df, i, "Install Guide",  install_url)
            safe_set(df, i, "Lead Time",      get_lead_time(driver))

            # 9. Legend icons
            for lbl, val in get_legend_icons(driver).items():
                safe_set(df, i, lbl, val)

            # 10. Selected Options (currently chosen values)
            col_opts, raw_opts = get_selected_options(driver)
            for col_name, val in col_opts.items():
                safe_set(df, i, col_name, val)
            for raw_lbl, val in raw_opts.items():
                if "cushion" in raw_lbl.lower():
                    safe_set(df, i, "Cushion", val)

            # 11. ProductSpecifications tab
            click_tab(driver, wait, "ProductSpecifications")
            spec_data   = extract_tab_data(driver, "ProductSpecifications")
            spec_filled = 0
            for lbl, val in spec_data.items():
                ll = lbl.lower().strip()
                if ll in SKIP_LABELS:
                    continue
                col = match_spec_column(lbl)
                if col is None:
                    col = lbl
                    with open(UNMATCHED_LOG, "a", encoding="utf-8") as f:
                        f.write(f"[ProductSpec] {lbl}\n")
                safe_set(df, i, col, val)
                spec_filled += 1

            # 12. Shipping tab
            ship_filled = 0
            if click_tab(driver, wait, "Shipping"):
                ship_data = extract_tab_data(driver, "Shipping")
                for lbl, val in ship_data.items():
                    col = match_shipping_column(lbl)
                    if col is None:
                        col = lbl
                        with open(UNMATCHED_LOG, "a", encoding="utf-8") as f:
                            f.write(f"[Shipping] {lbl}\n")
                    safe_set(df, i, col, val)
                    ship_filled += 1

            print(
                f"[{idx}/{total}] ✅  {url.split('/')[-2]}\n"
                f"         SKU={df.at[i, 'SKU']}  "
                f"Tabs={list(custom_opts.keys())}  "
                f"Options≈{total_options}  "
                f"Specs={spec_filled}  Shipping={ship_filled}"
            )

        except Exception as exc:
            print(f"[{idx}/{total}] ⚠️  ERROR — {url}\n   {exc}")

    # Final column order: fixed first, then dynamic (alphabetical)
    fixed_present = [c for c in FIXED_COLUMNS if c in df.columns]
    dynamic_extra = sorted(c for c in df.columns if c not in FIXED_COLUMNS)
    df = df[fixed_present + dynamic_extra]

    df.to_excel(OUTPUT_XLSX, index=False)
    print(f"\n✅  Saved → {OUTPUT_XLSX}  ({len(df)} rows × {len(df.columns)} columns)")
    print(f"📄  Unmatched labels log → {UNMATCHED_LOG}")


if __name__ == "__main__":
    main()