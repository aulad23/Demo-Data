# kravet_scraper_pipeline.py
# Combined Step 2 (Selenium scraping) + Step 3 (data normalization)
#
# INPUT:  kravet_Nightstands_step1.xlsx
# OUTPUT: kravet_Nightstands_final.xlsx
#
# Details table rows are scraped directly into individual columns (e.g. "Brand",
# "Collection", "Wood Type" …). Hidden rows (display:none) are skipped.
# A separate normalization pass produces clean numeric/unit columns
# (Width, Depth, Height … in inches; Weight in lbs).

import re
import time
import pandas as pd
from fractions import Fraction
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager

# ─────────────────────────────────────────────
#  I/O PATHS  (change as needed)
# ─────────────────────────────────────────────
IN_PATH  = "kravet_Floor_Lamps_step1.xlsx"
OUT_PATH = "kravet_Floor_Lamps_final.xlsx"

# ─────────────────────────────────────────────
#  STEP 2 — Selenium scraping
# ─────────────────────────────────────────────
df = pd.read_excel(IN_PATH)

options = webdriver.ChromeOptions()
# options.binary_location = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
# options.add_argument("--headless=new")

service = Service(ChromeDriverManager().install())
driver  = webdriver.Chrome(service=service, options=options)

if "Description" not in df.columns:
    df["Description"] = ""

for index, row in df.iterrows():
    url = row.get("Product URL") or row.get("Product link")
    if not url or str(url).lower().startswith("nan"):
        continue

    try:
        driver.get(url)
        time.sleep(4)

        # --- DETAILS: each visible row → its own column ---
        try:
            detail_rows = driver.find_elements(
                By.CSS_SELECTOR,
                "#details table#product-attribute-specs-table tbody tr"
            )
            for tr in detail_rows:
                # Skip hidden rows (style="display: none;")
                if not tr.is_displayed():
                    continue
                key = tr.find_element(By.CSS_SELECTOR, "th").text.strip()
                val = tr.find_element(By.CSS_SELECTOR, "td").text.strip()
                if not key or not val:
                    continue
                if key not in df.columns:
                    df[key] = ""
                df.at[index, key] = val
        except Exception:
            pass

        # --- RESOURCES → Product Info ---
        try:
            # Click the Resources tab to load it
            resources_tab = driver.find_element(By.CSS_SELECTOR, '[aria-labelledby="tab-label-resources"], #tab-label-resources')
            driver.execute_script("arguments[0].click();", resources_tab)
            time.sleep(1)
            resource_links = driver.find_elements(
                By.CSS_SELECTOR,
                "#resources table#product-resources-table td.col.data a"
            )
            links = []
            for a in resource_links:
                href = a.get_attribute("href")
                if href:
                    links.append(href.strip())
            if "Product Info" not in df.columns:
                df["Product Info"] = ""
            df.at[index, "Product Info"] = ", ".join(links)
        except Exception:
            pass

        # --- DESCRIPTION ---
        try:
            desc_el = driver.find_element(By.CSS_SELECTOR, "div.product-description-container")
            df.at[index, "Description"] = desc_el.text.strip()
        except Exception:
            df.at[index, "Description"] = ""

        print(f"✓ Row {index+1}: {row.get('Product Name', '(no name)')}")

    except Exception as e:
        print(f"✗ Row {index+1} error: {e}")

driver.quit()
print("✅ Scraping complete.")

# ─────────────────────────────────────────────
#  STEP 3 — Normalization helpers
# ─────────────────────────────────────────────

# ── Inches-only ──────────────────────────────
INCH_PATTERN = re.compile(
    r'(?i)(?P<val>\d+(?:\.\d+)?(?:\s+\d+/\d+)?|\d+/\d+)\s*(?:["″]|in\.?|inch(?:es)?)\b'
)

def _to_float_str(num_text: str) -> str:
    num_text = num_text.strip()
    if " " in num_text and "/" in num_text:
        whole, frac = num_text.split(None, 1)
        try:
            return f"{float(whole) + float(Fraction(frac)):.4f}".rstrip("0").rstrip(".")
        except Exception:
            pass
    if "/" in num_text:
        try:
            return f"{float(Fraction(num_text)):.4f}".rstrip("0").rstrip(".")
        except Exception:
            pass
    try:
        return f"{float(num_text):.4f}".rstrip("0").rstrip(".")
    except Exception:
        return ""

def keep_inches_only(text: str) -> str:
    if not text:
        return ""
    m = INCH_PATTERN.search(text)
    if m:
        return _to_float_str(m.group("val"))
    # Fallback: plain number + "in" (e.g. "23.25 in")
    m2 = re.search(r'(\d+(?:\.\d+)?)\s*in\b', text, re.I)
    if m2:
        return _to_float_str(m2.group(1))
    return ""

# ── Pounds-only ──────────────────────────────
LB_PATTERN = re.compile(r'(?i)(?P<val>\d+(?:\.\d+)?)\s*(?:lb|lbs|pounds?)\b')
KG_PATTERN = re.compile(r'(?i)(?P<val>\d+(?:\.\d+)?)\s*(?:kg|kilograms?)\b')

def keep_pounds_only(text: str) -> str:
    if not text:
        return ""
    m = LB_PATTERN.search(text)
    if m:
        try:
            return str(float(m.group("val"))).rstrip("0").rstrip(".")
        except Exception:
            return ""
    m = KG_PATTERN.search(text)
    if m:
        try:
            return f"{float(m.group('val')) * 2.20462:.2f}".rstrip("0").rstrip(".")
        except Exception:
            return ""
    return ""

# ── Base normalization ────────────────────────
CANDELABRA_RE = re.compile(r'(?i)\b(candelabra|candleabra|cand\.)\s*(?:base)?\b')
MEDIUM_RE     = re.compile(r'(?i)\b(medium|std\.?|standard)\s*(?:edison\s*)?(?:base)?\b')
E12_RE        = re.compile(r'(?i)\bE\s*12\b')
E26_27_RE     = re.compile(r'(?i)\bE\s*2[67]\b')

def classify_base(s: str) -> str:
    if not s: return ""
    if CANDELABRA_RE.search(s) or E12_RE.search(s):   return "Candelabra"
    if MEDIUM_RE.search(s)     or E26_27_RE.search(s): return "Medium"
    return s.strip()

def normalize_yes_no(text: str) -> str:
    if not text: return ""
    t = text.strip().lower()
    if any(w in t for w in ["yes", "available", "supported"]) and "not" not in t and "no" not in t:
        return "Yes"
    if any(w in t for w in ["no", "not available", "unavailable"]):
        return "No"
    return text.strip()

# ─────────────────────────────────────────────
#  Helper: get Series from first matching column
# ─────────────────────────────────────────────
def dcol(df, *keys):
    for k in keys:
        if k in df.columns:
            return df[k].fillna("").astype(str)
    return pd.Series([""] * len(df), index=df.index)

# ─────────────────────────────────────────────
#  STEP 3 — Build normalized output columns
# ─────────────────────────────────────────────

# Dimensions (inches)
df["Width"]    = dcol(df, "Width", "Overall Width", "W").apply(keep_inches_only)
df["Depth"]    = dcol(df, "Depth", "Overall Depth", "D", "Projection").apply(keep_inches_only)
df["Diameter"] = dcol(df, "Diameter", "Dia.", "Dia", "Overall Diameter").apply(keep_inches_only)
df["Height"]   = dcol(df, "Height", "Overall Height", "Fixture Height", "O/A Height").apply(keep_inches_only)
df["Length"]   = dcol(df, "Length", "Overall Length", "L").apply(keep_inches_only)

# Use Length as Depth fallback when Depth is empty
df["Depth"] = df["Depth"].mask(df["Depth"].eq("") & df["Length"].ne(""), df["Length"])

# Weight (lbs)
df["Weight"] = dcol(df, "Weight", "Net Weight", "Fixture Weight", "Overall Weight").apply(keep_pounds_only)

# Finish / Color
df["Finish"] = dcol(df, "Finish", "Finishes", "Finish/Color", "Color/Finish", "Metal Finish", "Wood Finish").str.strip()
df["Color"]  = dcol(df, "Color",  "Finish Color", "Shade Color", "Glass Color").str.strip()

# Lighting fields
df["Socket"]            = dcol(df, "Socket Type", "Socket")
df["Wattage"]           = dcol(df, "Wattage", "Max Wattage", "Max Watts")
df["Lightsource"]       = dcol(df, "Light Source", "Lightsource", "Lamp Type", "Bulb Type")
df["Color Temperature"] = dcol(df, "Color Temperature", "Kelvin", "CCT")
df["Extension"]         = dcol(df, "Extension", "Ext.")
df["Rating"]            = dcol(df, "Rating", "UL Rating", "ETL Rating", "Damp Rated", "Wet Rated", "Dry Rated")
df["Shade Details"]     = dcol(df, "Shade Details", "Shade", "Shade Material")
df["Canopy"]            = dcol(df, "Canopy Dimensions", "Canopy")
df["Chain Length"]      = dcol(df, "Chain Length", "Chain", "Overall Chain Length", "Chain or Cable Length")
df["Base"]              = dcol(df, "Socket Type", "Socket", "Lamp Base", "Base").apply(classify_base)

# Furniture fields
df["Seat Number"]    = dcol(df, "Seat Number", "Seats", "Seating Capacity")
df["Base/Foot Type"] = dcol(df, "Base/Foot Type", "Base Type", "Foot Type", "Base Style", "Leg Base", "Base/Foot")
df["COM Available"]  = dcol(df, "COM Available", "COM/COL Available", "COM/COL/COT Available").apply(normalize_yes_no)
df["COM"]            = dcol(df, "COM")
df["COL"]            = dcol(df, "COL")
df["COT"]            = dcol(df, "COT")
df["Arm Height"]     = dcol(df, "Arm Height", "Armrest Height").apply(keep_inches_only)
df["Seat Height"]    = dcol(df, "Seat Height").apply(keep_inches_only)
df["Seat Depth"]     = dcol(df, "Seat Depth").apply(keep_inches_only)
df["Cushion"]        = dcol(df, "Cushion", "Cushion Type", "Cushion Fill", "Seat Cushion")

# ─────────────────────────────────────────────
#  Product Family Id
# ─────────────────────────────────────────────
def get_family_id(name: str) -> str:
    if not name or str(name).lower() == "nan":
        return ""
    m = re.search(r'[,\-_&]', str(name))
    if m:
        return name[:m.start()].strip()
    return name.strip()

df["Product Family Id"] = df["Product Name"].fillna("").astype(str).apply(get_family_id)

# ─────────────────────────────────────────────
#  Final column order
# ─────────────────────────────────────────────
FIXED_COLS = [
    "Product URL", "Image URL", "Product Name", "Product Family Id", "SKU", "Description",
    "Width", "Depth", "Diameter", "Height", "Length", "Weight",
    "Finish", "Color",
    "Socket", "Wattage", "Lightsource", "Color Temperature",
    "Extension", "Rating", "Shade Details", "Base", "Canopy", "Chain Length",
    "Seat Number", "Base/Foot Type", "COM Available", "COM", "COL", "COT",
    "Arm Height", "Seat Height", "Seat Depth", "Cushion",
    "Product Info",
]

for col in FIXED_COLS:
    if col not in df.columns:
        df[col] = ""

# Keys already consumed by FIXED_COLS normalization — drop their "D: " versions
CONSUMED_KEYS = {
    "Width", "Overall Width", "W",
    "Depth", "Overall Depth", "D", "Projection",
    "Diameter", "Dia.", "Dia", "Overall Diameter",
    "Height", "Overall Height", "Fixture Height", "O/A Height",
    "Length", "Overall Length", "L",
    "Weight", "Net Weight", "Fixture Weight", "Overall Weight",
    "Finish", "Finishes", "Finish/Color", "Color/Finish", "Metal Finish", "Wood Finish",
    "Color", "Finish Color", "Shade Color", "Glass Color",
    "Socket Type", "Socket",
    "Wattage", "Max Wattage", "Max Watts",
    "Light Source", "Lightsource", "Lamp Type", "Bulb Type",
    "Color Temperature", "Kelvin", "CCT",
    "Extension", "Ext.",
    "Rating", "UL Rating", "ETL Rating", "Damp Rated", "Wet Rated", "Dry Rated",
    "Shade Details", "Shade", "Shade Material",
    "Canopy Dimensions", "Canopy",
    "Chain Length", "Chain", "Overall Chain Length", "Chain or Cable Length",
    "Lamp Base", "Base",
    "Seat Number", "Seats", "Seating Capacity",
    "Base/Foot Type", "Base Type", "Foot Type", "Base Style", "Leg Base", "Base/Foot",
    "COM Available", "COM/COL Available", "COM/COL/COT Available",
    "COM", "COL", "COT",
    "Arm Height", "Armrest Height",
    "Seat Height", "Seat Depth",
    "Cushion", "Cushion Type", "Cushion Fill", "Seat Cushion",
}

# Only keep scraped detail columns that were NOT already processed into a FIXED_COL
# These are columns added during scraping that are not in FIXED_COLS
scrape_added = [c for c in df.columns if c not in FIXED_COLS and c != "Product Info"]
detail_cols = [c for c in scrape_added if c not in CONSUMED_KEYS]

# Drop consumed columns (already normalized into FIXED_COLS)
consumed_dcols = [c for c in scrape_added if c in CONSUMED_KEYS]
df.drop(columns=consumed_dcols, inplace=True, errors="ignore")

# Any remaining original columns
other_cols = [c for c in df.columns if c not in FIXED_COLS and c not in detail_cols]

df = df[FIXED_COLS + detail_cols + other_cols]

# ─────────────────────────────────────────────
#  Save
# ─────────────────────────────────────────────
df.to_excel(OUT_PATH, index=False)
print(f"✅ Done. Saved to {OUT_PATH}")