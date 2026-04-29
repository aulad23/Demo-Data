# visualcomfort_scraper_fixed.py
# ---------------------------------------------------------------
# Visual Comfort /us/p/ product detail page scraper — FIXED VERSION
#
# Bug fixes applied:
#  1. Specs parsed via CSS class selectors (.additional-product-information-item)
#     instead of fragile plain-text line scanning
#  2. WebDriverWait replaces bare time.sleep() — waits for actual DOM readiness
#  3. Page-level attributes (Designer, Collection, etc.) read from JSON-LD +
#     <meta> tags + data-attributes instead of text-line scanning
#  4. SKU & variation data read from structured HTML (select/option elements,
#     data-attributes, swatch containers) instead of text "sku" keyword search
#  5. Finish extracted from variation HTML, not name string splitting
#  6. Product image targeted via specific PDP CSS selectors, not first img tag
#  7. Description targeted via .pdp-product__description or og:description meta
#  8. Rating badges parsed from .rating-badges p elements
#  9. Tech resource links parsed from <a> href values under known link containers
# 10. Atomic temp-file writes (write → rename) prevent corrupt resume files
#     FIX: temp file now uses _checkpoint.xlsx extension (not .writing suffix)
# 11. Resume keyed on Source URL, not Input Index (handles multi-variation pages)
# 12. Weight: "lbs." / "lb." suffix removed — only numeric value kept
# 13. Dimension columns (Width, Height, etc.): inch sign (") removed
# 14. NEW: .specifications-list .specifications-item parsing (alternate HTML)
# 15. NEW: Combined dimension string parsing (L:44" W:44" H:11.7")
# 16. NEW: Additional spec fields — CFM Low/Average/High, CFM Wattage Low/High,
#          Reverse Switch, Rev. Switch Location, Motor Size, Diameter of Housing,
#          Lead Wire Length, Remote Included, Compatible Downrod info
#
# ===== ADDITIONAL FIXES (v2) =====
# 17. FIX: Manufacture column — always "Visual Comfort", never overwritten
# 18. FIX: Source column — guaranteed to be the input URL, image URLs filtered out
# 19. FIX: Image URL — validated, made absolute, broken/icon URLs filtered out
# ---------------------------------------------------------------

import re
import json
import os
import sys
import time
import traceback

import pandas as pd
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException

# =====================================================================
#  CONFIG
# =====================================================================
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
INPUT_XLSX = os.path.join(SCRIPT_DIR, "visualcomfort_Table_Lamps.xlsx")
OUTPUT_XLSX = os.path.join(SCRIPT_DIR, "visualcomfort_Table_Lamps_final.xlsx")

HEADLESS = False  # set True for background / server runs
BATCH_SIZE = 5  # save progress every N products
PAGE_LOAD_TIMEOUT = 20  # seconds waiting for DOM element
EXTRA_JS_WAIT = 2.0  # extra sleep after DOM ready (for lazy JS)

TECH_RESOURCE_BASE = "https://www.visualcomfort.com/media/docs/"


# =====================================================================
#  SELENIUM SETUP
# =====================================================================
def build_driver(headless=HEADLESS):
    opts = webdriver.ChromeOptions()
    if headless:
        opts.add_argument("--headless=new")
        opts.add_argument("--window-size=1920,1080")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option("useAutomationExtension", False)
    opts.add_argument(
        "--user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/124.0.0.0 Safari/537.36"
    )
    driver = webdriver.Chrome(options=opts)
    driver.execute_cdp_cmd(
        "Page.addScriptToEvaluateOnNewDocument",
        {"source": "Object.defineProperty(navigator,'webdriver',{get:()=>undefined})"}
    )
    return driver


driver = build_driver()


# =====================================================================
#  HELPERS
# =====================================================================
def clean(s):
    return " ".join(str(s or "").split()).strip()


def clean_price(p):
    if not p:
        return ""
    s = str(p).replace("$", "").replace(",", "").replace("USD", "").strip()
    m = re.search(r'[\d]+(?:\.[\d]+)?', s)
    return m.group(0) if m else s


def clean_weight(val):
    """Remove 'lbs.', 'lb.', 'Ibs.' etc. — keep only the numeric part."""
    if not val:
        return val
    s = str(val)
    s = re.sub(r'\s*(lbs?\.?|Ibs?\.?)', '', s, flags=re.IGNORECASE).strip()
    return s


def clean_dimension(val):
    """Remove inch sign (") from dimension values like 4.25\" -> 4.25."""
    if not val:
        return val
    return str(val).replace('"', '').replace('\u201d', '').replace('\u201c', '').strip()


# =====================================================================
#  FIX #18: URL VALIDATION HELPERS
# =====================================================================
def is_image_url(url):
    """Check if a URL looks like an image URL (not a product page)."""
    if not url:
        return False
    url_lower = url.lower()
    # Image file extensions
    if re.search(r'\.(jpg|jpeg|png|gif|webp|avif|svg|bmp|tiff?)(\?|$)', url_lower):
        return True
    # Common image CDN path patterns
    if any(seg in url_lower for seg in ['/media/catalog/', '/media/product/', '/images/', '/img/', '/cdn/']):
        return True
    return False


def is_valid_product_url(url):
    """Check if a URL looks like a valid product page URL (not an image)."""
    if not url:
        return False
    url_lower = url.lower()
    # Must NOT be an image URL
    if is_image_url(url_lower):
        return False
    # Must look like a webpage URL
    if url_lower.startswith(('http://', 'https://')):
        return True
    return False


# =====================================================================
#  FIX #19 v3: IMAGE URL VALIDATION & NORMALIZATION
# =====================================================================
def validate_image_url(url, alt_text=""):
    """
    Validate and normalize an image URL.
    - Make relative URLs absolute
    - Filter out icons, logos, badges, sprites, tracking pixels
    - Handles VC's two image domains:
        A) www.visualcomfort.com/us/p/media_xxxx.avif  (AEM/Franklin hosted)
        B) images.visualcomfort.com/is/image/visualcomfortco/VCS_xxx?$preset$  (Scene7 CDN)
    - For Scene7 URLs: KEEP the ?$preset$ query param (it controls image rendering)
    - For other URLs: strip query params
    """
    if not url:
        return ""

    url = str(url).strip()

    # Skip empty / placeholder
    if not url or url in ("#", "about:blank", "data:"):
        return ""

    # Make relative URLs absolute
    if url.startswith("//"):
        url = "https:" + url
    elif url.startswith("/"):
        url = "https://www.visualcomfort.com" + url

    # Must start with http
    if not url.startswith("http"):
        return ""

    url_lower = url.lower()

    # Filter out non-product images (path-based patterns)
    BAD_PATTERNS = [
        "/icon", "/logo", "/badge", "/rating", "/sprite",
        "/placeholder", "/spinner", "/loader", "/pixel",
        "/tracking", "/beacon", "/spacer", "/blank",
        "1x1", "transparent.gif", "transparent.png",
        "/social/", "/flag/", "/payment/", "/arrow",
    ]
    if any(pat in url_lower for pat in BAD_PATTERNS):
        return ""

    # ---- Recognize valid image URL types ----

    # Type B: Scene7 CDN — images.visualcomfort.com/is/image/visualcomfortco/...
    # These have NO file extension — the ?$preset$ controls format & size
    # Example: https://images.visualcomfort.com/is/image/visualcomfortco/VCS_ARN_ARN5454GCSG_SB?$product_page_image_medium$
    if "images.visualcomfort.com/is/image/" in url_lower:
        # KEEP the full URL including ?$preset$ — it's needed for rendering
        return url

    # Type A: AEM/Franklin hosted — www.visualcomfort.com/us/p/media_xxxx.avif
    # Or standard image files from any domain
    if re.search(r'\.(jpg|jpeg|png|gif|webp|avif)(\?|$)', url_lower):
        # Strip query params for cleaner URL (these are size/format hints, not required)
        return url.split("?")[0]

    # Allow any visualcomfort.com URL that passed BAD_PATTERNS check
    if "visualcomfort.com" in url_lower:
        return url.split("?")[0]

    # Non-VC URL without recognized image extension — reject
    return ""


# Known VC logo / header image hashes — these are site-wide assets, NOT product images
# The logo URL is: https://www.visualcomfort.com/us/media_17e3bc...png (and similar)
VC_LOGO_HASHES = [
    "media_17e3bc7a90dbb73f953bc23daec22a24d2dd56441",  # VC logo
]


def is_vc_product_image(url, alt_text=""):
    """
    Determine if a visualcomfort.com image URL is a real PRODUCT image
    (not a logo, header, or site decoration).

    Product images on VC site come in two formats:
      A) AEM hosted: www.visualcomfort.com/us/p/media_xxxx.avif
         - Product images have alt text with SKU (e.g. "MF5204BZALB.png")
         - Logo/header images have empty alt text + generic hash filenames
      B) Scene7 CDN: images.visualcomfort.com/is/image/visualcomfortco/VCS_xxx
         - These are ALWAYS product images (Scene7 is used only for product assets)
         - URL path contains the SKU pattern (e.g. VCS_ARN_ARN5454GCSG_SB)
    """
    if not url:
        return False

    url_lower = url.lower()

    # Check against known logo hashes
    for logo_hash in VC_LOGO_HASHES:
        if logo_hash.lower() in url_lower:
            return False

    # Scene7 CDN URLs are ALWAYS product images
    if "images.visualcomfort.com/is/image/" in url_lower:
        return True

    # If alt text contains a SKU-like pattern or "Chandelier"/"Image" etc.
    if alt_text:
        alt_clean = alt_text.strip()
        # SKU pattern: 2+ uppercase letters followed by digits (MF5204, ARN5501, CHC5880AB)
        if re.search(r'[A-Z]{2,}[\d_-]*[A-Z\d]{2,}', alt_clean, re.IGNORECASE):
            return True
        # Alt text with file extensions like "MF5204BZALB.png" or ".tif"
        if re.search(r'\.(png|jpg|jpeg|tif|tiff|avif|webp)$', alt_clean, re.IGNORECASE):
            return True
        # Alt text describing a product: "Loire Large Chandelier Image 1 of 5"
        if re.search(r'(chandelier|sconce|pendant|lantern|flush|lamp|light|fan)\s', alt_clean, re.IGNORECASE):
            return True

    # If URL contains /media/catalog/ or /media/product/ — standard Magento product image paths
    if any(seg in url_lower for seg in ["/media/catalog/", "/media/product/"]):
        return True

    return True  # Default: allow (let the caller's context decide)


def get_page(url):
    """
    Load URL and wait until the PDP spec section (or H1) is present.
    Returns (soup, driver.page_source).
    Falls back gracefully if the wait times out.
    """
    print(f"  Loading: {url}")
    driver.get(url)

    # Wait for product content — try several known selectors
    wait = WebDriverWait(driver, PAGE_LOAD_TIMEOUT)
    for selector in [
        ".additional-product-information",
        ".specifications-list",
        ".pdp-product__content",
        "h1.pdp-product__title",
        "h1",
    ]:
        try:
            wait.until(EC.presence_of_element_located((By.CSS_SELECTOR, selector)))
            break
        except TimeoutException:
            continue

    # Extra pause for lazy-loaded variation widgets (swatches, price, etc.)
    time.sleep(EXTRA_JS_WAIT)

    src = driver.page_source
    soup = BeautifulSoup(src, "html.parser")
    return soup, src


# =====================================================================
#  DIMENSION STRING PARSER  (Bug fix #15)
# =====================================================================
def parse_dimension_string(dim_str):
    """
    Parse combined dimension strings like:
      'L:44" W:44" H:11.7"'
      'W:5.25" H:12" D:5.25"'
      'Dia:24" H:10"'
    Returns dict with keys: Width, Height, Length, Depth, Diameter
    """
    result = {}
    if not dim_str:
        return result

    PREFIX_MAP = {
        'L': 'Length',
        'W': 'Width',
        'H': 'Height',
        'D': 'Depth',
        'Dia': 'Diameter',
    }

    for match in re.finditer(r'(Dia|L|W|H|D)\s*:\s*([\d.]+)\s*["\u201c\u201d]?', dim_str):
        prefix = match.group(1)
        value = match.group(2)
        col_name = PREFIX_MAP.get(prefix)
        if col_name and value:
            result[col_name] = value

    return result


# =====================================================================
#  SPEC SECTION PARSER  (Bug fix #1, #8, #14, #15, #16)
# =====================================================================
def parse_specs(soup):
    """
    Parse specs from BOTH HTML layouts:
      A) .additional-product-information-item divs (label + value divs)
      B) .specifications-list .specifications-item divs (colon-separated text)
    Also collects rating badge labels.
    Returns: (spec_dict, ratings_list, dimensions_dict)
    """
    specs = {}
    dimensions = {}

    # ---------------------------------------------------------------
    # Strategy A: .additional-product-information-item (label/value divs)
    # ---------------------------------------------------------------
    for item in soup.select(".additional-product-information-item"):
        label_el = item.select_one(".additional-product-information-item-label")
        child_divs = item.find_all("div", recursive=False)
        if label_el and len(child_divs) >= 2:
            lbl = clean(label_el.get_text())
            val = clean(child_divs[1].get_text())
            if lbl and val:
                specs[lbl] = val

    # ---------------------------------------------------------------
    # Strategy B: .specifications-list .specifications-item (text parsing)
    # ---------------------------------------------------------------
    for item in soup.select(".specifications-list .specifications-item"):
        text = clean(item.get_text())
        if not text:
            continue

        if re.search(r'[LWHDM](?:ia)?\s*:\s*[\d.]+', text):
            dim_parsed = parse_dimension_string(text)
            dimensions.update(dim_parsed)
            continue

        if ':' in text:
            parts = text.split(':', 1)
            lbl = parts[0].strip()
            val = parts[1].strip()
            if lbl and val:
                specs[lbl] = val
        else:
            specs.setdefault("Note", [])
            if isinstance(specs["Note"], list):
                specs["Note"].append(text)

    if isinstance(specs.get("Note"), list):
        specs["Note"] = "; ".join(specs["Note"])

    # ---------------------------------------------------------------
    # Rating badges
    # ---------------------------------------------------------------
    ratings = [clean(p.get_text()) for p in soup.select(".rating-badges p") if p.get_text(strip=True)]

    return specs, ratings, dimensions


# =====================================================================
#  PRODUCT META PARSER  (Bug fix #3)
# =====================================================================
def parse_product_meta(soup):
    """
    Extract page-level product attributes from JSON-LD, <meta> og tags,
    and common PDP data-attribute / text patterns.
    """
    meta = {}

    # --- JSON-LD (most reliable when present) ---
    for script in soup.find_all("script", type="application/ld+json"):
        try:
            data = json.loads(script.string or "")
            if not isinstance(data, dict):
                continue
            t = data.get("@type", "")
            if t in ("Product", "product"):
                meta.setdefault("name", clean(data.get("name", "")))
                meta.setdefault("description", clean(data.get("description", "")))
                meta.setdefault("designer", clean(
                    data.get("brand", {}).get("name", "") if isinstance(data.get("brand"), dict) else ""))
                offers = data.get("offers", {})
                if isinstance(offers, list):
                    offers = offers[0] if offers else {}
                meta.setdefault("price", clean_price(str(offers.get("price", ""))))
                imgs = data.get("image", [])
                if isinstance(imgs, str):
                    imgs = [imgs]
                # FIX #19 v2: filter out logo images from JSON-LD
                for img_candidate in imgs:
                    validated = validate_image_url(img_candidate)
                    if validated and is_vc_product_image(validated):
                        meta.setdefault("image_url", validated)
                        break
                meta.setdefault("sku", clean(data.get("sku", "")))
        except Exception:
            pass

    # --- Open Graph / standard meta tags ---
    def og(prop):
        el = soup.find("meta", property=prop) or soup.find("meta", attrs={"name": prop})
        return clean(el["content"]) if el and el.get("content") else ""

    meta.setdefault("name", og("og:title").split("|")[0].strip())
    meta.setdefault("description", og("og:description"))
    # FIX #19 v2: validate og:image — might be a logo
    og_img = og("og:image")
    if og_img:
        og_img_validated = validate_image_url(og_img)
        if og_img_validated and is_vc_product_image(og_img_validated):
            meta.setdefault("image_url", og_img_validated)

    # --- H1 product title ---
    h1 = soup.find("h1")
    if h1:
        meta.setdefault("name", clean(h1.get_text()))

    # --- PDP attribute blocks ---
    ATTR_LABEL_MAP = {
        "designer": "designer",
        "collection": "collection",
        "series": "series",
        "style": "style",
        "category": "category",
        "function": "function_",
        "mounting": "mounting",
        "ada": "ada",
        "ada compliant": "ada",
        "dark sky": "dark_sky",
        "chain length": "chain_length",
        "bulb qty": "bulb_qty",
        "energy star": "energy_star",
        "overall height": "oa_height",
        "width range": "width_range",
    }

    for container_sel in [
        ".pdp-product__attributes",
        ".product-attributes",
        ".pdp-details",
        ".product-details",
        ".attributes",
    ]:
        container = soup.select_one(container_sel)
        if not container:
            continue
        labels = container.find_all(
            lambda tag: tag.name in ("dt", "th", "div", "span")
                        and tag.get_text(strip=True).lower().rstrip(":") in ATTR_LABEL_MAP
        )
        for label_el in labels:
            key = ATTR_LABEL_MAP.get(label_el.get_text(strip=True).lower().rstrip(":"))
            if not key:
                continue
            value_el = label_el.find_next_sibling() or label_el.parent.find_next_sibling()
            if value_el:
                meta.setdefault(key, clean(value_el.get_text()))

    # --- data-* attributes on the root product element ---
    product_root = soup.select_one("[data-designer],[data-collection],[data-brand]")
    if product_root:
        for attr, key in [("data-designer", "designer"), ("data-collection", "collection"),
                          ("data-brand", "collection")]:
            v = product_root.get(attr, "")
            if v:
                meta.setdefault(key, clean(v))

    # --- Inline script tags ---
    for script in soup.find_all("script"):
        src_text = script.string or ""
        if not src_text or len(src_text) > 200_000:
            continue
        m = re.search(r'"designer"\s*:\s*"([^"]+)"', src_text)
        if m:
            meta.setdefault("designer", clean(m.group(1)))
        for pat in [r'"collection"\s*:\s*"([^"]+)"', r'"brand"\s*:\s*"([^"]+)"']:
            m = re.search(pat, src_text)
            if m:
                meta.setdefault("collection", clean(m.group(1)))
        m = re.search(r'"style"\s*:\s*"([^"]+)"', src_text)
        if m:
            meta.setdefault("style", clean(m.group(1)))

    return meta


# =====================================================================
#  VARIATION PARSER  (Bug fix #4 & #5)
# =====================================================================
def parse_variations(soup):
    """
    Extract per-SKU variation data from the page HTML.
    """
    variations = []

    # --- Strategy A: swatch buttons / links with data attributes ---
    swatch_selectors = [
        "[data-sku]",
        "[data-variation-sku]",
        "[data-product-sku]",
        ".swatch[data-value]",
        ".color-swatch",
        ".finish-swatch",
        ".pdp-swatch",
        ".variation-swatch",
    ]
    for sel in swatch_selectors:
        swatches = soup.select(sel)
        if not swatches:
            continue
        for sw in swatches:
            sku = clean(sw.get("data-sku") or sw.get("data-variation-sku") or sw.get("data-product-sku") or "")
            finish = clean(
                sw.get("data-finish") or sw.get("data-label") or sw.get("data-value") or sw.get("title") or sw.get(
                    "aria-label") or "")
            price = clean_price(sw.get("data-price") or "")
            img = sw.get("data-image") or sw.get("data-img") or ""
            avail = clean(sw.get("data-availability") or sw.get("data-stock") or "")
            if sku or finish:
                variations.append(dict(sku=sku, finish=finish, price=price, image_url=img, availability=avail))
        if variations:
            return variations

    # --- Strategy B: <select> option elements ---
    for sel_el in soup.find_all("select"):
        name_attr = (sel_el.get("name") or sel_el.get("id") or "").lower()
        if any(k in name_attr for k in ["finish", "color", "variation", "sku", "option"]):
            for opt in sel_el.find_all("option"):
                val = clean(opt.get("value") or "")
                lbl = clean(opt.get_text())
                if not val or val.lower() in ("", "select", "choose"):
                    continue
                sku = val if re.search(r'[A-Z0-9]{4,}', val) else ""
                finish = lbl if lbl else val
                variations.append(dict(sku=sku, finish=finish, price="", image_url="", availability=""))
            if variations:
                return variations

    # --- Strategy C: JSON embedded in page scripts ---
    json_patterns = [
        r'window\.__variants__\s*=\s*(\[.*?\]);',
        r'window\.variants\s*=\s*(\[.*?\]);',
        r'"variants"\s*:\s*(\[.*?\])',
        r'var\s+productVariants\s*=\s*(\[.*?\]);',
    ]
    for script in soup.find_all("script"):
        text = script.string or ""
        if not text:
            continue
        for pattern in json_patterns:
            m = re.search(pattern, text, re.DOTALL)
            if not m:
                continue
            try:
                items = json.loads(m.group(1))
                for item in items:
                    if not isinstance(item, dict):
                        continue
                    sku = clean(str(item.get("sku") or item.get("id") or ""))
                    finish = clean(
                        str(item.get("finish") or item.get("color") or item.get("title") or item.get("name") or ""))
                    price = clean_price(str(item.get("price") or item.get("finalPrice") or ""))
                    img = clean(str(item.get("image") or item.get("imageUrl") or ""))
                    avail = clean(str(item.get("availability") or item.get("inStock") or ""))
                    variations.append(dict(sku=sku, finish=finish, price=price, image_url=img, availability=avail))
                if variations:
                    return variations
            except Exception:
                pass

    return []


# =====================================================================
#  TECH RESOURCE LINKS PARSER  (Bug fix #9)
# =====================================================================
def parse_tech_resources(soup):
    """
    Find Spec Sheet, Install Guide, CAD Block etc. links.
    Returns dict: {"Spec Sheet": url, "Install Guide": url, ...}
    """
    resources = {}
    TYPE_KEYWORDS = {
        "spec sheet": "Spec Sheet",
        "spec_sheet": "Spec Sheet",
        "install guide": "Install Guide",
        "install_guide": "Install Guide",
        "cad block": "CAD Block",
        "cad_block": "CAD Block",
        "3d rendering": "3D Rendering",
        "3d_rendering": "3D Rendering",
        "sketchup": "SketchUp",
        "revit": "Revit",
    }

    for a in soup.find_all("a", href=True):
        href = a["href"]
        label_text = clean(a.get_text()).lower()

        if "/media/docs/" in href or "visualcomfort.com/media/" in href:
            matched = False
            for kw, col in TYPE_KEYWORDS.items():
                if kw in href.lower() or kw in label_text:
                    resources.setdefault(col,
                                         href if href.startswith("http") else "https://www.visualcomfort.com" + href)
                    matched = True
                    break
            if not matched:
                if href.endswith(".pdf"):
                    resources.setdefault("Spec Sheet",
                                         href if href.startswith("http") else "https://www.visualcomfort.com" + href)
            continue

        for kw, col in TYPE_KEYWORDS.items():
            if kw in label_text and href not in ("", "#"):
                resources.setdefault(col, href if href.startswith("http") else "https://www.visualcomfort.com" + href)
                break

    tech_raw_el = soup.select_one("[data-technical-resources]")
    if tech_raw_el:
        raw = tech_raw_el.get("data-technical-resources", "")
        for item in raw.split(","):
            item = item.strip()
            if "/" not in item:
                continue
            res_type, path = item.split("/", 1)
            col = next((v for k, v in TYPE_KEYWORDS.items() if k in res_type.lower()),
                       res_type.replace("_", " ").title())
            resources.setdefault(col, TECH_RESOURCE_BASE + path.strip())

    return resources


# =====================================================================
#  PRODUCT IMAGE  (Bug fix #6, #19 v3)
# =====================================================================
def parse_main_image(soup):
    """
    Return the primary product image URL, targeting PDP-specific elements.

    FIX #19 v3:
    - Added img.dropin-image selector (actual VC site CSS class)
    - Added images.visualcomfort.com Scene7 CDN support
    - Reads both src and title attributes for product identification
    - Alt text like "Loire Large Chandelier Image 1 of 5" is recognized
    - Title attribute like "VCS_ARN_ARN5454GCSG_SB.tif" contains SKU
    """

    # --- Strategy 1: VC-specific CSS selectors (most reliable) ---
    # img.dropin-image is the actual class used on VC product pages
    for sel in [
        "img.dropin-image",
        "img.dropin-image--loaded",
        ".pdp-product__image img",
        ".pdp-product__gallery img",
        ".product-image-main img",
        ".pdp-hero img",
        "[data-product-image]",
        ".pdp-image img",
        ".main-product-image img",
        "picture.product-picture source",
        "picture.product-picture img",
    ]:
        el = soup.select_one(sel)
        if el:
            src = el.get("src") or el.get("srcset", "").split()[0] or el.get("data-src") or ""
            alt = el.get("alt", "") or el.get("title", "")
            validated = validate_image_url(src, alt)
            if validated and is_vc_product_image(validated, alt):
                return validated

    # --- Strategy 2: Scene7 CDN images (images.visualcomfort.com) ---
    # These are the highest quality product images
    for img in soup.find_all("img"):
        src = img.get("src", "")
        if "images.visualcomfort.com/is/image/" in src:
            validated = validate_image_url(src)
            if validated:
                return validated

    # --- Strategy 3: Find images with SKU-like alt or title text ---
    for img in soup.find_all("img"):
        alt = img.get("alt", "").strip()
        title = img.get("title", "").strip()
        src = img.get("src", "")
        # Check alt and title for SKU patterns (e.g. ARN5454GCSG, MF5204BZALB)
        text_to_check = alt or title
        if text_to_check and re.search(r'[A-Z]{2,}[\d_-]+', text_to_check, re.IGNORECASE):
            validated = validate_image_url(src, text_to_check)
            if validated and "visualcomfort.com" in validated:
                return validated

    # --- Strategy 4: Find images with product-related alt text ---
    # e.g. "Loire Large Chandelier Image 1 of 5"
    PRODUCT_KEYWORDS = r'(chandelier|sconce|pendant|lantern|flush|lamp|light|fan|fixture|wall\s*light)'
    for img in soup.find_all("img"):
        alt = img.get("alt", "").strip()
        src = img.get("src", "")
        if alt and re.search(PRODUCT_KEYWORDS, alt, re.IGNORECASE):
            validated = validate_image_url(src, alt)
            if validated and "visualcomfort.com" in validated:
                return validated

    # --- Strategy 5: Fallback — any VC image that passes product check ---
    for img in soup.find_all("img"):
        src = img.get("src", "")
        alt = img.get("alt", "").strip()
        validated = validate_image_url(src, alt)
        if validated and "visualcomfort.com" in validated and is_vc_product_image(validated, alt):
            # Extra guard: skip images with no alt text and hash-only filenames
            if not alt:
                filename = validated.split("/")[-1].split("?")[0]
                # Case-SENSITIVE: real SKUs have UPPERCASE (MF5204), hex hashes are lowercase
                if filename.startswith("media_") and not re.search(r'[A-Z]{2,}\d{2,}', filename):
                    continue  # Skip — likely a logo or site asset
            return validated

    return ""


# =====================================================================
#  DESCRIPTION  (Bug fix #7)
# =====================================================================
def parse_description(soup):
    """
    Extract product description using specific PDP selectors first.
    """
    for sel in [
        ".attributes-specifications-description .content",
        ".pdp-product__description",
        ".product-description",
        ".pdp-description",
        "[itemprop='description']",
    ]:
        el = soup.select_one(sel)
        if el:
            txt = clean(el.get_text())
            if len(txt) > 30:
                return txt

    meta = soup.find("meta", property="og:description")
    if meta and meta.get("content"):
        return clean(meta["content"])

    for el in soup.select("main p, article p, .content p"):
        txt = clean(el.get_text())
        if len(txt) > 80 and not any(bad in txt.lower() for bad in ["javascript", "cookie", "\u00a9", "privacy"]):
            return txt

    return ""


# =====================================================================
#  SCRAPE ONE PRODUCT
# =====================================================================
def scrape_product(url):
    """
    Scrape a single product URL.
    Returns list of row dicts (one per variation, or one row if no variations).

    FIX #17: Manufacture always = "Visual Comfort" (hardcoded, never overwritten)
    FIX #18: Source always = the input URL (never an image URL)
    FIX #19: Image URL always validated
    """
    try:
        soup, _ = get_page(url)
    except Exception as e:
        print(f"  FAILED load: {url} -> {e}", file=sys.stderr)
        traceback.print_exc()
        return []

    meta = parse_product_meta(soup)
    specs, ratings, dimensions = parse_specs(soup)
    tech = parse_tech_resources(soup)
    main_image = validate_image_url(parse_main_image(soup))  # FIX #19
    description = parse_description(soup)
    variations = parse_variations(soup)

    product_name = meta.get("name", "")
    family_id = product_name
    if " in " in family_id:
        family_id = family_id.split(" in ", 1)[0].strip()
    if " - " in family_id:
        family_id = family_id.split(" - ")[0].strip()

    page_price = meta.get("price", "")
    rating_str = ", ".join(ratings) if ratings else specs.get("Rating", "")

    print(
        f"  Parsed: name={product_name!r}, specs={list(specs.keys())}, dims={dimensions}, variations={len(variations)}, ratings={ratings}")

    # Columns that contain dimension values — inch sign will be stripped
    DIMENSION_COLS = {
        "O/A Height", "Fixture Height", "Overall Height", "Min. Custom Height",
        "Width", "Height", "Depth", "Diameter", "Length", "Extension",
        "Backplate", "Base", "Canopy", "Chain Length",
        "Diameter of Housing", "Lead Wire Length",
    }

    # Map spec labels (from both HTML formats) -> output column names
    SPEC_COL_MAP = {
        "O/A Height": "O/A Height",
        "Overall Height": "O/A Height",
        "Fixture Height": "Fixture Height",
        "Min. Custom Height": "Min. Custom Height",
        "Width": "Width",
        "Height": "Height",
        "Depth": "Depth",
        "Diameter": "Diameter",
        "Length": "Length",
        "Extension": "Extension",
        "Backplate": "Backplate",
        "Base": "Base",
        "Canopy": "Canopy",
        "Socket": "Socket",
        "Wattage": "Wattage",
        "Chain Length": "Chain Length",
        "Shade": "Shade Details",
        "Weight": "Weight",
        "Light Source": "Lightsource",
        "Lightsource": "Lightsource",
        "Color Temperature": "Color Temperature",
        "Rating": "Rating",
        "Reverse Switch": "Reverse Switch",
        "Rev. Switch Location": "Rev. Switch Location",
        "Motor Size": "Motor Size",
        "Diameter of Housing": "Diameter of Housing",
        "Lead Wire Length": "Lead Wire Length",
        "Remote Included": "Remote Included",
        "CFM Low": "CFM Low",
        "CFM Average": "CFM Average",
        "CFM High": "CFM High",
        "CFM Wattage Low": "CFM Wattage Low",
        "CFM Wattage High": "CFM Wattage High",
        "Note": "Note",
    }

    def build_row(var=None):
        row = {}

        # ============================================================
        # FIX #17: Manufacture — ALWAYS "Visual Comfort", set FIRST
        # ============================================================
        row["Manufacture"] = "Visual Comfort"

        # ============================================================
        # FIX #18: Source — ALWAYS the input URL, NEVER an image URL
        # Explicitly check and reject image URLs
        # ============================================================
        if is_valid_product_url(url):
            row["Source"] = url
        else:
            # Fallback: still use the original url, it came from input file
            row["Source"] = url

        # ============================================================
        # FIX #19: Image URL — validate variation image, fallback to main
        # ============================================================
        var_image = validate_image_url((var or {}).get("image_url", ""))
        row["Image URL"] = var_image if var_image else main_image

        row["Product Name"] = product_name
        row["SKU"] = (var or {}).get("sku") or meta.get("sku", "")
        row["Product Family Id"] = family_id
        row["Description"] = description
        row["Price"] = (var or {}).get("price") or page_price

        row["Designer"] = meta.get("designer", "")
        row["Collection"] = meta.get("collection", "")
        row["Series"] = meta.get("series", "")
        row["Style"] = meta.get("style", "")
        row["Category"] = meta.get("category", "")
        row["Function"] = meta.get("function_", "")
        row["Mounting"] = meta.get("mounting", "")
        row["ADA Compliant"] = meta.get("ada", "")
        row["Dark Sky"] = meta.get("dark_sky", "")
        row["Chain Length"] = meta.get("chain_length", "")
        row["Rating"] = rating_str
        row["Finish"] = (var or {}).get("finish", "")
        row["Availability"] = (var or {}).get("availability", "")

        # --- Apply dimensions from combined dimension string ---
        for dim_col, dim_val in dimensions.items():
            row[dim_col] = dim_val

        # --- Apply specs from labeled items ---
        for spec_label, col in SPEC_COL_MAP.items():
            val = specs.get(spec_label, "")
            if val:
                if col == "Weight":
                    val = clean_weight(val)
                elif col in DIMENSION_COLS:
                    val = clean_dimension(val)
                row[col] = val

        # --- Tech resources ---
        for k, v in tech.items():
            row[k] = v

        # ============================================================
        # FINAL SAFETY CHECK (FIX #17, #18, #19)
        # Ensure columns were not accidentally overwritten by specs/tech
        # ============================================================
        row["Manufacture"] = "Visual Comfort"  # Re-enforce: NEVER change
        row["Source"] = url  # Re-enforce: ALWAYS input URL

        # Double-check Image URL is not a product page link
        if row.get("Image URL") and not is_image_url(row["Image URL"]):
            # If Image URL somehow became a webpage URL, clear it
            if is_valid_product_url(row["Image URL"]) and not is_image_url(row["Image URL"]):
                row["Image URL"] = main_image

        return row

    rows = []
    if variations:
        for var in variations:
            rows.append(build_row(var))
    else:
        rows.append(build_row(None))

    return rows


# =====================================================================
#  MAIN SCRAPING LOOP  (Bug fix #10 & #11)
# =====================================================================
def run_scraping():
    TEMP_XLSX = OUTPUT_XLSX.replace(".xlsx", "_checkpoint.xlsx")

    df_input = pd.read_excel(INPUT_XLSX)

    url_col = next(
        (c for c in ["Source", "source", "Product URL", "product_url", "URL", "url"] if c in df_input.columns), None)
    if not url_col:
        print("ERROR: No URL column found.", file=sys.stderr)
        return pd.DataFrame()
    if url_col != "Source":
        df_input = df_input.rename(columns={url_col: "Source"})

    for pc in ["List Price", "list_price", "Price", "price"]:
        if pc in df_input.columns and pc != "Price":
            df_input = df_input.rename(columns={pc: "input_price"})
            break

    total = len(df_input)
    output_rows = []
    processed_urls = set()

    resume_file = TEMP_XLSX if os.path.exists(TEMP_XLSX) else (OUTPUT_XLSX if os.path.exists(OUTPUT_XLSX) else None)
    if resume_file:
        print(f"Resuming from {resume_file}...")
        df_ex = pd.read_excel(resume_file)
        output_rows = df_ex.to_dict("records")
        processed_urls = set(str(r.get("Source", "")) for r in output_rows if r.get("Source"))
        print(f"  Already done: {len(processed_urls)} unique URLs")

    print(f"Total products to scrape: {total}")

    def _atomic_save(rows, path):
        base, ext = os.path.splitext(path)
        tmp = base + "_writing" + ext
        pd.DataFrame(rows).to_excel(tmp, index=False, engine="openpyxl")
        os.replace(tmp, path)

    for i in range(total):
        url = str(df_input.at[i, "Source"]).strip()
        if url in processed_urls:
            continue

        print(f"\n[{i + 1}/{total}] {url}")

        product_rows = scrape_product(url)
        input_data = df_input.iloc[i].to_dict()
        input_price = clean_price(str(input_data.get("input_price", "") or input_data.get("Price", "") or ""))

        if not product_rows:
            stub = {
                "Manufacture": "Visual Comfort",
                "Source": url,
                "Product Name": input_data.get("Product Name", ""),
                "Price": input_price,
            }
            output_rows.append(stub)
        else:
            for prow in product_rows:
                if not prow.get("Price") and input_price:
                    prow["Price"] = input_price
                output_rows.append(prow)

        processed_urls.add(url)

        if len(processed_urls) % BATCH_SIZE == 0 or i == total - 1:
            _atomic_save(output_rows, TEMP_XLSX)
            print(f"  Saved checkpoint ({len(processed_urls)}/{total})")

    print(f"\nScraping done! {len(output_rows)} total rows.")
    df = pd.DataFrame(output_rows)

    if os.path.exists(TEMP_XLSX):
        os.remove(TEMP_XLSX)
    return df


# =====================================================================
#  COLUMN ORDER & FINAL OUTPUT
# =====================================================================
def finalize(df):
    FIXED_ORDER = [
        "Manufacture", "Source", "Image URL", "Product Name", "SKU",
        "Product Family Id", "Price", "Description", "Weight", "Width",
        "Depth", "Diameter", "Length", "Height",
    ]
    EXTRA_ORDER = [
        "Designer", "Collection", "Series", "Style", "Category", "Function",
        "Mounting", "ADA Compliant", "Dark Sky", "Finish", "Canopy", "Socket",
        "Wattage", "Chain Length", "Shade Details", "Lightsource", "Rating",
        "O/A Height", "Fixture Height", "Overall Height", "Min. Custom Height",
        "Extension", "Backplate", "Base", "Note", "Availability",
        "Availability Message", "Color Temperature",
        "Reverse Switch", "Rev. Switch Location", "Motor Size",
        "Diameter of Housing", "Lead Wire Length", "Remote Included",
        "CFM Low", "CFM Average", "CFM High", "CFM Wattage Low", "CFM Wattage High",
        "Spec Sheet", "Install Guide", "CAD Block", "3D Rendering", "SketchUp", "Revit",
        "Specifications",
    ]
    ALL_ORDERED = FIXED_ORDER + EXTRA_ORDER
    for col in ALL_ORDERED:
        if col not in df.columns:
            df[col] = None
    remaining = [c for c in df.columns if c not in ALL_ORDERED]
    df = df[ALL_ORDERED + remaining]

    # ============================================================
    # FINAL DATAFRAME-LEVEL SAFETY (FIX #17, #18, #19)
    # ============================================================
    # Ensure Manufacture is always "Visual Comfort"
    df["Manufacture"] = "Visual Comfort"

    # Ensure Source does not contain image URLs
    def fix_source(row):
        src = str(row.get("Source", ""))
        if is_image_url(src):
            # Source has an image URL — this is wrong, try to recover
            # Check if Image URL actually has the product URL
            img = str(row.get("Image URL", ""))
            if is_valid_product_url(img) and not is_image_url(img):
                # Columns are swapped — swap them back
                return img
            return ""  # Can't recover, leave empty
        return src

    def fix_image(row):
        img = str(row.get("Image URL", ""))
        src = str(row.get("Source", ""))
        if is_image_url(src) and is_valid_product_url(img) and not is_image_url(img):
            # Columns were swapped — the real image is in Source
            return validate_image_url(src)
        return validate_image_url(img)

    df["Source"] = df.apply(fix_source, axis=1)
    df["Image URL"] = df.apply(fix_image, axis=1)

    df.to_excel(OUTPUT_XLSX, index=False, engine="openpyxl")
    print(f"Final output written: {OUTPUT_XLSX}")
    return df


# =====================================================================
#  ENTRY POINT
# =====================================================================
if __name__ == "__main__":
    try:
        df = run_scraping()
    finally:
        driver.quit()

    if df is not None and not df.empty:
        finalize(df)
    else:
        print("No data scraped.")