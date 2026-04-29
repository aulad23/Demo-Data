import os
import re
import time
import pandas as pd
from bs4 import BeautifulSoup
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager

# ==== Save/Load from same folder as script ====
script_dir = os.path.dirname(os.path.abspath(__file__))
input_file = os.path.join(script_dir, "alliedmaker_Floor-Lamps.xlsx")
output_file = os.path.join(script_dir, "alliedmaker_Floor-Lampsp_details.xlsx")

# ==== Read Excel ====
df = pd.read_excel(input_file)

# --- Normalize column names (Url → URL) ---
if "Product Url" in df.columns and "Product URL" not in df.columns:
    df.rename(columns={"Product Url": "Product URL"}, inplace=True)
if "Image Url" in df.columns and "Image URL" not in df.columns:
    df.rename(columns={"Image Url": "Image URL"}, inplace=True)

# Ensure required columns exist
for col in [
    "Description",
    "Weight",
    "Dimensions",
    "Width",
    "Depth",
    "Diameter",
    "Length",
    "Height",
    "List Price",
    "SKU",
    "Product Family Id",
    "Lamping",
]:
    if col not in df.columns:
        df[col] = ""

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
def extract_dimension_values(dim_text: str):
    """
    Parse dimension text like:
    '1.75” L x 5.25” W x 5.25” H'
    '31.5" Dia. x 26"H'
    and return dict for Width, Depth, Diameter, Height, Length
    """
    dims = {
        "Width": "",
        "Depth": "",
        "Diameter": "",
        "Height": "",
        "Length": "",
    }
    if not dim_text:
        return dims

    # Normalize quotes
    text = dim_text.replace("″", '"').replace("’", "'")
    # Split on x or comma
    parts = re.split(r'[x,]', text)

    def extract_number(part):
        match = re.search(r'([\d\.]+)', part)
        return match.group(1) if match else ""

    for part in parts:
        part = part.strip()

        # DIA first to avoid D in DIA
        if re.search(r'\bDIA\b', part, re.IGNORECASE):
            dims["Diameter"] = extract_number(part)
        elif re.search(r'\bW\b', part, re.IGNORECASE):
            dims["Width"] = extract_number(part)
        elif re.search(r'\bH\b', part, re.IGNORECASE):
            dims["Height"] = extract_number(part)
        elif re.search(r'\bL\b', part, re.IGNORECASE):
            # L -> Length
            dims["Length"] = extract_number(part)
        elif re.search(r'\bD\b', part, re.IGNORECASE):
            # D -> Depth
            dims["Depth"] = extract_number(part)

    return dims


def extract_weight_number(text: str) -> str:
    """
    '8.25 lbs' → '8.25'
    '3 lb' → '3'
    """
    if not isinstance(text, str):
        return ""
    m = re.search(r'([\d\.]+)', text)
    if m:
        return m.group(1)
    return text.strip()


def save_with_order(df: pd.DataFrame, path: str):
    # Desired final column order
    desired_cols = [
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
        "Lamping",
    ]

    # Make sure those columns exist
    for c in desired_cols:
        if c not in df.columns:
            df[c] = ""

    ordered = desired_cols + [c for c in df.columns if c not in desired_cols]
    df_out = df[ordered]
    df_out.to_excel(path, index=False)


# ==== Start Scraping ====
for i, row in df.iterrows():
    url = row.get("Product URL")

    if not isinstance(url, str) or not url.startswith("http"):
        continue

    try:
        driver.get(url)
        time.sleep(2.5)
        soup = BeautifulSoup(driver.page_source, "html.parser")

        # ---- Description ----
        desc_block = soup.find("div", class_="product-detail-text")
        desc_p = ""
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

        # ---- List Price ----
        list_price = ""
        price_span = soup.find(
            "span",
            class_="product-views-price-lead",
            attrs={"itemprop": "price"}
        )
        if price_span:
            # Example: "$1,450.00  +"
            list_price = price_span.get_text(strip=True)

        # ---- Specs (Weight, Dimensions, Lamping, etc.) ----
        weight = ""
        dim_text = ""
        lamping = ""
        dims = {
            "Width": "",
            "Depth": "",
            "Diameter": "",
            "Length": "",
            "Height": "",

        }

        spec_lists = soup.find_all("ul", class_="product-details-text-specs")
        for ul in spec_lists:
            for li in ul.find_all("li"):
                label_tag = li.find("h4")
                value_tag = li.find("p")
                if not label_tag or not value_tag:
                    continue

                label = label_tag.get_text(strip=True).upper()
                value = value_tag.get_text(strip=True)

                if "WEIGHT" in label:
                    # Store only numeric part in Weight column
                    weight = extract_weight_number(value)
                elif "DIMENSIONS" in label:
                    dim_text = value.strip()
                    dims = extract_dimension_values(dim_text)
                elif "LAMPING" in label:
                    lamping = value.strip()

        # ---- Product Family Id (same as Product Name) ----
        product_name = row.get("Product Name", "")
        product_family_id = product_name

        # ---- Save Extracted ----
        df.at[i, "Weight"] = weight
        df.at[i, "Dimensions"] = dim_text
        df.at[i, "Width"] = dims["Width"]
        df.at[i, "Depth"] = dims["Depth"]
        df.at[i, "Diameter"] = dims["Diameter"]
        df.at[i, "Height"] = dims["Height"]
        df.at[i, "Length"] = dims["Length"]
        df.at[i, "SKU"] = sku
        df.at[i, "List Price"] = list_price
        df.at[i, "Product Family Id"] = product_family_id
        df.at[i, "Lamping"] = lamping

        print(f"[{i+1}/{len(df)}] ✅ {product_name}")
        print(f"   URL: {url}")
        print(f"   Dimensions raw: {dim_text}")
        print(
            f"   W:{dims['Width']} | D:{dims['Depth']} | Dia:{dims['Diameter']} "
            f"| L:{dims['Length']} | H:{dims['Height']} | Weight:{weight}"
        )
        print(f"   SKU: {sku} | Price: {list_price} | Lamping: {lamping}")

        # Auto-save batch with correct column order
        if (i + 1) % 5 == 0 or (i + 1) == len(df):
            save_with_order(df, output_file)
            print(f"💾 Batch saved up to row {i+1}")

    except Exception as e:
        print(f"[{i+1}] ❌ Error: {e}")

driver.quit()
save_with_order(df, output_file)

print(f"\n✅ Completed! File saved to:\n{output_file}")
