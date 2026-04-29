import pandas as pd
import requests
from bs4 import BeautifulSoup
import re
import json
import time
import random
from datetime import datetime
import os

# ========= Settings =========
SHOW_PREVIEW_ROWS = 3
AUTOSAVE_EVERY = 25
TIMEOUT = 30

# ======== File paths ========
input_path = "theodore_Consoles.xlsx"
output_path = "theodore_Consoles_Final.xlsx"

# ======== Read input ========
# If a Final file already exists, resume from it (skip already-scraped rows)
if os.path.exists(output_path):
    df = pd.read_excel(output_path)
    already_done = df["Description"].notna().sum()
    print(f"📂 Resuming from existing Final file: {already_done}/{len(df)} rows already scraped")
else:
    df = pd.read_excel(input_path)

# ======== Rename old column names to new ones ========
rename_map = {
    "Product URL": "Source",
    "List Price": "Price",
}
df.rename(columns={k: v for k, v in rename_map.items() if k in df.columns}, inplace=True)

# ======== Ensure all columns in client-specified order ========
final_columns = [
    "Manufacturer",
    "Source", "Image URL", "Product Name", "SKU", "Product Family Name",
    "Description", "Price", "Weight", "Net Weight",
    "Width", "Depth", "Diameter", "Height",
    "Finish", "Collection", "Room / Type", "Main Materials",
    "Shapes Materials", "Seat Height", "Arm Height",
    "Inside Seat Depth", "Inside Seat Width", "Furniture Care"
]

for col in final_columns:
    if col not in df.columns:
        df[col] = None

df = df.reindex(columns=final_columns)

# ======== Fill Manufacturer column ========
df["Manufacturer"] = "Theodore Alexander"

# ======== Helpers ========
HDRS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
    "Accept-Encoding": "gzip, deflate, br",
    "Connection": "keep-alive",
    "Upgrade-Insecure-Requests": "1",
    "Sec-Fetch-Dest": "document",
    "Sec-Fetch-Mode": "navigate",
    "Sec-Fetch-Site": "same-origin",
    "Referer": "https://theodorealexander.com/",
}

# Use a persistent session so cookies are shared across requests (avoids bot detection)
SESSION = requests.Session()
SESSION.headers.update(HDRS)
# Warm up: visit homepage once to get session cookies
try:
    SESSION.get("https://theodorealexander.com/", timeout=20)
except Exception:
    pass

def clean_text(s):
    if not s:
        return None
    return re.sub(r"\s+", " ", s).strip()

# 🆕 Unicode fraction to decimal mapping
FRACTION_MAP = {
    "½": ".5", "¼": ".25", "¾": ".75",
    "⅓": ".33", "⅔": ".67",
    "⅛": ".125", "⅜": ".375", "⅝": ".625", "⅞": ".875",
    "⅕": ".2", "⅖": ".4", "⅗": ".6", "⅘": ".8",
    "⅙": ".17", "⅚": ".83",
}

def convert_fractions(s):
    """
    Converts Unicode fractions to decimals.
    e.g. '68½' → '68.5', '27¾' → '27.75'
    """
    if not s:
        return s
    s = str(s)
    for frac, dec in FRACTION_MAP.items():
        s = s.replace(frac, dec)
    return s

# 🆕 Extract only the numeric value from strings like "23 in", "234 lbs", "18 in (45.72 cm)"
def extract_number_only(s):
    """
    Takes a string like '23 in', '234 lbs', '68½ in'
    and returns just the number as a string, e.g. '23', '234', '68.5'.
    Returns None if no number found.
    """
    if not s:
        return None
    s = str(s).strip()
    s = convert_fractions(s)
    # Remove everything inside parentheses first
    s = re.sub(r"\(.*?\)", "", s).strip()
    # Find the first number (integer or decimal)
    match = re.search(r"[\d]+(?:\.[\d]+)?", s)
    if match:
        return match.group()
    return None

def extract_description(psoup):
    blk = psoup.select_one("div.product_detail_info_description > p")
    if blk:
        return clean_text(blk.get_text())
    block = psoup.select_one("div.product_desc")
    if block:
        return clean_text(block.get_text(" ", strip=True))
    nav_detail = psoup.select_one("#nav-detail .col-xl-8")
    if nav_detail:
        p = nav_detail.find("p")
        if p:
            return clean_text(p.get_text(" ", strip=True))
    p_any = psoup.find("p")
    return clean_text(p_any.get_text()) if p_any else None

def extract_dimensions_including_diameter(psoup):
    result = {"Width": None, "Depth": None, "Height": None, "Diameter": None}
    table = psoup.select_one("table.tableDimension")
    if not table:
        return result

    headers = []
    thead = table.find("thead")
    if thead:
        ths = thead.find_all("th")
        for th in ths:
            headers.append(clean_text(th.get_text()) or "")

    name_to_idx = {}
    for i, h in enumerate(headers):
        hl = (h or "").strip().lower()
        if hl in ["width", "depth", "height", "diameter"]:
            name_to_idx[hl.capitalize()] = i

    body_rows = table.select("tr.tableBodyDimension")
    in_row = None
    for tr in body_rows:
        th = tr.find("th")
        if th and (clean_text(th.get_text()) or "").lower() == "in":
            in_row = tr
            break
    if not in_row:
        return result

    cells = [in_row.find("th")] + in_row.find_all("td")

    for key, idx in name_to_idx.items():
        if idx < len(cells):
            raw = clean_text(cells[idx].get_text())
            # 🆕 Convert fractions like ½ → .5, then extract number
            raw = convert_fractions(raw)
            result[key] = raw

    return result

def extract_finish(psoup):
    for li in psoup.select("div.col-xl-8.col-md-12.w-100 li"):
        label = li.select_one("span.product_tab_content_detail-title")
        if label and "finish" in label.get_text(strip=True).lower():
            val = li.select_one("span.col-xl-8")
            if val:
                return clean_text(val.get_text())
    return None

# 🆕 Extract only Gross Weight — number only, no "lbs"
def extract_weight(psoup):
    rows = psoup.select("div.row.p-0.m-0.w-100")
    for row in rows:
        title_div = row.select_one(".product_tab_content_detail-title")
        if not title_div:
            continue
        title_text = clean_text(title_div.get_text(" ", strip=True)).lower()
        if "gross weight" in title_text:
            content_div = row.select_one(".product_tab_content_detail-content")
            if content_div:
                all_spans = content_div.find_all("span")
                for sp in all_spans:
                    val = clean_text(sp.get_text())
                    if val and re.search(r"\d", val):
                        # 🆕 Return number only
                        return extract_number_only(val)
    return None

def extract_price(psoup):
    candidates = psoup.select(".price, .product-price, [data-price], .ta-price")
    for c in candidates:
        txt = clean_text(c.get_text())
        if txt and re.search(r"[\$£€]\s?\d", txt):
            return txt
    for tag in psoup.find_all(string=re.compile(r"list\s*price", re.I)):
        parent = tag.parent
        if parent:
            txt = clean_text(parent.get_text(" ", strip=True))
            if txt and re.search(r"[\$£€]\s?\d", txt):
                return txt
    return None

# ======== Extract from Details tab ========
def extract_details_tab_fields(psoup):
    fields = {
        "Collection": None,
        "Room / Type": None,
        "Main Materials": None,
        "Shapes Materials": None,
        "Net Weight": None,
        "Seat Height": None,
        "Arm Height": None,
        "Inside Seat Depth": None,
        "Inside Seat Width": None,
    }

    # 🆕 Fields that need number-only extraction
    numeric_fields = {"Net Weight", "Seat Height", "Arm Height", "Inside Seat Depth", "Inside Seat Width"}

    detail_rows = psoup.select("div#nav-detail div.row.p-0.m-0.w-100")
    for row in detail_rows:
        title = row.select_one("span.product_tab_content_detail-title, div.product_tab_content_detail-title span")
        value = row.select_one("span.col-xl-8, div.product_tab_content_detail-content")
        if not title or not value:
            continue

        label = clean_text(title.get_text(":"))
        val = clean_text(value.get_text(" ", strip=True))
        if not label or not val:
            continue

        for key in fields.keys():
            if key.lower() in label.lower():
                # 🆕 If it's a numeric field, extract number only
                if key in numeric_fields:
                    fields[key] = extract_number_only(val)
                else:
                    fields[key] = val
                break

    # Special handle for Room / Type links
    if not fields["Room / Type"]:
        room_el = psoup.select_one(
            "div#nav-detail span.product_tab_content_detail-title:-soup-contains('Room / Type')"
        )
        if room_el:
            next_span = room_el.find_next("span", class_="col-xl-8")
            if next_span:
                links = [a.get("title") for a in next_span.find_all("a", title=True)]
                if links:
                    fields["Room / Type"] = " / ".join(links)

    return fields

# 🆕 Extract itemDto JSON from page script
def extract_item_dto(raw_html):
    """Extracts the itemDto JSON object from inline script tag."""
    match = re.search(r'var\s+itemDto\s*=\s*(\{.*?\});', raw_html, re.DOTALL)
    if match:
        try:
            return json.loads(match.group(1))
        except Exception:
            return None
    return None

# 🆕 Extract Resource PDFs by constructing URLs from itemDto data
def extract_resource_pdfs(raw_html):
    """
    PDFs are loaded via JS, not in static HTML.
    We construct URLs from parentCode + collection name and verify with HEAD requests.
    Returns dict like {"TA Illuminations Catalog": "https://...pdf"}
    """
    pdfs = {}
    BASE = "https://theodorealexander.sirv.com/website/Frontend/Live/assests/pdf"

    item_dto = extract_item_dto(raw_html)
    if not item_dto:
        return pdfs

    parent_code = item_dto.get("parentCode", "")
    if not parent_code:
        return pdfs

    # Get collection name
    collection = item_dto.get("collection")
    col_name = ""
    if isinstance(collection, dict):
        col_name = collection.get("name", "") or collection.get("displayName", "")
    elif isinstance(collection, str):
        col_name = collection

    # Build candidate PDF URLs
    candidates = {}

    # 1. Assembly Instruction
    candidates["Assembly Instruction"] = f"{BASE}/Assembly_Instruction/{parent_code}.pdf"

    # 2. Detailed Dimensions
    candidates["Detailed Dimensions"] = f"{BASE}/Detailed_Dimensions/{parent_code}.pdf"

    # 3. Collection Catalog (e.g. "TA Illuminations" → "TA-Illuminations-Catalog.pdf")
    if col_name:
        catalog_slug = col_name.strip().replace(" ", "-")
        candidates[f"{col_name} Catalog"] = f"{BASE}/{catalog_slug}-Catalog.pdf"

    # 4. SubCollection Catalog
    sub_collection = item_dto.get("subCollection")
    if isinstance(sub_collection, dict):
        sub_name = sub_collection.get("name", "")
        if sub_name and sub_name != col_name:
            sub_slug = sub_name.strip().replace(" ", "-")
            candidates[f"{sub_name} Catalog"] = f"{BASE}/{sub_slug}-Catalog.pdf"

    # Verify each URL with HEAD request
    for name, pdf_url in candidates.items():
        try:
            r = SESSION.head(pdf_url, timeout=10, allow_redirects=True)
            if r.status_code == 200:
                pdfs[name] = pdf_url
        except Exception:
            continue

    return pdfs

# 🆕 Extract Furniture Care items
def extract_furniture_care(psoup, raw_html=None):
    """
    Extracts furniture care material names.
    Returns string like "Wood, Brass" or None.
    """
    care_items = []

    # Strategy 1: Search in #nav-care container
    care_section = psoup.find(id="nav-care")
    if care_section:
        for span in care_section.select("span.product_tab_content_furnitureCare_furniture-name"):
            name = clean_text(span.get_text())
            if name and name not in care_items:
                care_items.append(name)

    # Strategy 2: Global search for furniture care spans
    if not care_items:
        for span in psoup.select("span.product_tab_content_furnitureCare_furniture-name"):
            name = clean_text(span.get_text())
            if name and name not in care_items:
                care_items.append(name)

    # Strategy 3: Search raw HTML with regex
    if not care_items and raw_html:
        matches = re.findall(
            r'class="product_tab_content_furnitureCare_furniture-name"[^>]*>([^<]+)<',
            raw_html
        )
        for m in matches:
            name = clean_text(m)
            if name and name not in care_items:
                care_items.append(name)

    return ", ".join(care_items) if care_items else None

def short(s, n=90):
    if not s:
        return ""
    return s if len(s) <= n else s[:n-1] + "…"

def base_sku_prefix(sku):
    """Extract base SKU without color suffix (e.g. TA50242.C363 → TA50242)"""
    if not sku or (isinstance(sku, float)):
        return None
    s = str(sku).strip()
    s = re.sub(r'\.C\d+$', '', s, flags=re.I)
    return s.upper()

def autosave(df, path_xlsx):
    ts = datetime.now().strftime("%H:%M:%S")
    df.to_excel(path_xlsx, index=False)
    print(f"💾 [{ts}] Autosaved to: {path_xlsx}", flush=True)

def fetch_url(url):
    """
    Fetch a product page using the shared session (cookies + headers).
    If the URL returns 400/403 (color-variant URL rejected by server),
    automatically retry without the color-code suffix (e.g. -c401 → removed).
    Returns (raw_html, url_actually_used).
    """
    res = SESSION.get(url, timeout=TIMEOUT)
    if res.status_code not in (400, 403):
        res.raise_for_status()
        return res.text, url

    # Strip trailing color code e.g. -c401, -c332, -c374 from the path
    fallback_url = re.sub(r'-c\d+(?=[^/]*$)', '', url, flags=re.I)
    if fallback_url == url:
        res.raise_for_status()   # nothing to strip → propagate error

    print(f"  ↩ {res.status_code} → retrying base URL: {fallback_url}", flush=True)
    res2 = SESSION.get(fallback_url, timeout=TIMEOUT)
    res2.raise_for_status()
    return res2.text, fallback_url

# ======== Scrape loop ========
try:
    from tqdm import tqdm
    iterator = tqdm(df.iterrows(), total=len(df), desc="Scraping")
except Exception:
    iterator = df.iterrows()

count = 0
for idx, row in iterator:
    url = row.get("Source")
    if not isinstance(url, str) or not url.strip():
        continue

    # ✅ Skip rows that already have data (resume support)
    if pd.notna(df.at[idx, "Description"]) and str(df.at[idx, "Description"]).strip():
        continue

    try:
        raw_html, used_url = fetch_url(url)
        psoup = BeautifulSoup(raw_html, "html.parser")

        # Extract core fields
        df.at[idx, "Description"] = extract_description(psoup)
        dims = extract_dimensions_including_diameter(psoup)
        df.at[idx, "Width"]    = dims.get("Width")
        df.at[idx, "Depth"]    = dims.get("Depth")
        df.at[idx, "Height"]   = dims.get("Height")
        df.at[idx, "Diameter"] = dims.get("Diameter")
        df.at[idx, "Finish"]   = extract_finish(psoup)
        df.at[idx, "Weight"]   = extract_weight(psoup)
        df.at[idx, "Price"]    = extract_price(psoup)

        # Extract detail tab fields
        details = extract_details_tab_fields(psoup)
        for k, v in details.items():
            df.at[idx, k] = v

        # Extract Resource PDFs — each PDF name becomes a column, URL is the value
        pdfs = extract_resource_pdfs(raw_html)
        for pdf_name, pdf_url in pdfs.items():
            if pdf_name not in df.columns:
                df[pdf_name] = None
            df.at[idx, pdf_name] = pdf_url

        # Extract Furniture Care
        df.at[idx, "Furniture Care"] = extract_furniture_care(psoup, raw_html=raw_html)

        # Product Family Name = Product Name
        if "Product Name" in df.columns:
            df.at[idx, "Product Family Name"] = df.at[idx, "Product Name"]
        elif "Product" in df.columns:
            df.at[idx, "Product Family Name"] = df.at[idx, "Product"]

        count += 1

        pdf_count = len(pdfs)
        care_val = df.at[idx, "Furniture Care"]
        print(f"✅ {count}/{len(df)} | PDFs:{pdf_count} | Care:{'Yes' if care_val else 'No'} | {url}")

        if count <= SHOW_PREVIEW_ROWS:
            pdf_preview = " | ".join(pdfs.keys()) if pdfs else "None found"
            print(f"— Preview —")
            print(f"  Description: {short(df.at[idx,'Description'])}")
            print(f"  Gross Weight: {df.at[idx,'Weight']}")
            print(f"  Furniture Care: {care_val}")
            print(f"  Resource PDFs: {pdf_preview}")
            if pdfs:
                for k, v in pdfs.items():
                    print(f"    → {k}: {v}")
            print(f"— End —\n")

        if AUTOSAVE_EVERY and (count % AUTOSAVE_EVERY == 0):
            autosave(df, output_path)

        time.sleep(random.uniform(1.5, 3.5))

    except Exception as e:
        print(f"⚠️ Error scraping {url}: {e}", flush=True)

# ======== Sibling Copy Fallback ========
# For rows still missing after scraping, copy shared fields from another
# variant of the same base SKU (same product, different finish/color).
COPY_FIELDS = [
    "Product Family Name", "Description", "Weight", "Net Weight",
    "Width", "Depth", "Height", "Diameter",
    "Collection", "Room / Type", "Main Materials", "Shapes Materials",
    "Seat Height", "Arm Height", "Inside Seat Depth", "Inside Seat Width",
    "Furniture Care", "Detailed Dimensions", "Assembly Instruction",
] + [c for c in df.columns if "Catalog" in c]

still_missing = df["Description"].isnull()
if still_missing.any():
    filled = df[~still_missing].copy()
    filled["_base"] = filled["SKU"].apply(base_sku_prefix)
    sibling_copied = 0
    for idx, row in df[still_missing].iterrows():
        base = base_sku_prefix(row.get("SKU"))
        if not base:
            continue
        siblings = filled[filled["_base"] == base]
        if len(siblings) > 0:
            donor = siblings.iloc[0]
            for field in COPY_FIELDS:
                if field in df.columns and field in donor.index:
                    if pd.isna(df.at[idx, field]):
                        df.at[idx, field] = donor[field]
            sibling_copied += 1
            print(f"🔁 Sibling copy: {row.get('SKU')} ← {donor['SKU']}", flush=True)
    if sibling_copied:
        print(f"🔁 Sibling copy filled {sibling_copied} rows", flush=True)

remaining = df["Description"].isnull().sum()
if remaining:
    print(f"⚠️  {remaining} rows still missing (no sibling found)", flush=True)

# ======== Final Save ========
autosave(df, output_path)
print(f"🎯 Done! Total scraped: {count}/{len(df)}")