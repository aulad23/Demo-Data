import requests
from bs4 import BeautifulSoup
import pandas as pd
import os
import time
import re

# ------------------------------
# FILE PATHS (SCRIPT LOCATION)
# ------------------------------
script_folder = os.path.dirname(os.path.abspath(__file__))
input_file = os.path.join(script_folder, "Rugs.xlsx")
output_file = os.path.join(script_folder, "Rugs_Final.xlsx")

# Load input file
df = pd.read_excel(input_file)

# Columns to add
dimension_cols = [
    "Weight", "Width", "Depth", "Diameter", "Length", "Height",
    "Seat Depth", "Seat Height", "Seat Width", "Cushion", "Shade Details", "Base", "Canopy"
]

# ADDED NEW FEATURE COLUMNS
feature_cols = ["Finish", "Com", "Color", "Pattern"]

# ✅ NEW COLUMNS
new_cols = ["Price", "Dimensions", "Features", "More Information", "Warranty", "Care Instructions",
            "Assembly Required", "Specification Sheet", "Pillow Size", "Material"]

# Add missing columns
for col in ["SKU", "Product Family Id", "Description"] + dimension_cols + feature_cols + new_cols:
    if col not in df.columns:
        df[col] = ""

# ------------------------------
# PRODUCT FAMILY ID EXTRACTION
# ------------------------------
def extract_product_family(product_name):
    """Extracts the base product family name by removing suffixes like '- Dark'."""
    return re.sub(r" - .*", "", product_name)

# Apply the function to update the "Product Family Id" based on the "Product Name"
df["Product Family Id"] = df["Product Name"].apply(extract_product_family)

# ------------------------------
# Load previous progress
# ------------------------------
if os.path.exists(output_file):
    print("Previous output found — restoring progress...")
    old = pd.read_excel(output_file)
    for col in df.columns:
        if col in old.columns:
            df[col] = old[col]
    print("Progress restored!")

# ------------------------------
# HEADERS
# ------------------------------
headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/116.0 Safari/537.36"
}

# Function to clean dimension values
def clean_dimension(value):
    """Removes unwanted characters and keeps only numeric values, and returns only the first value if multiple values are present."""
    value = re.sub(r'[^\d.,]+', '', value)
    values = value.split(",")
    return values[0].strip()

# ✅ NEW: Extract List Price (Our Price — the lowest/first price shown)
# Tries multiple patterns to handle both gabby.com and gabriellawhite.com
def extract_list_price(soup):
    try:
        # --- Pattern 1: Original — <span class="body-l text-t-brand-foreground-secondary"><strong>$X</strong> ---
        price_span = soup.find("span", class_=lambda c: c and "body-l" in c and "text-t-brand-foreground-secondary" in c)
        if price_span:
            strong_tag = price_span.find("strong")
            if strong_tag:
                raw = strong_tag.get_text(separator="", strip=True)
                match = re.search(r'\$[\d,]+', raw)
                if match:
                    return match.group(0)

        # --- Pattern 2: Shopify JSON — <script id="ProductJson-..."> or application/json with "price" ---
        import json
        for script in soup.find_all("script", type="application/json"):
            try:
                data = json.loads(script.string or "")
                # Shopify stores price in cents
                price = data.get("price") or data.get("variants", [{}])[0].get("price")
                if price:
                    dollars = int(str(price).replace(",", "")) / 100
                    return f"${dollars:,.0f}"
            except Exception:
                pass

        # --- Pattern 3: data-product-price attribute ---
        price_el = soup.find(attrs={"data-product-price": True})
        if price_el:
            raw = price_el.get_text(strip=True)
            match = re.search(r'\$[\d,]+', raw)
            if match:
                return match.group(0)

        # --- Pattern 4: Common Shopify price class patterns ---
        for cls in ["price-item--regular", "price__current", "product__price", "price-item"]:
            el = soup.find(class_=lambda c: c and cls in c)
            if el:
                raw = el.get_text(strip=True)
                match = re.search(r'\$[\d,]+', raw)
                if match:
                    return match.group(0)

        # --- Pattern 5: Any <span> or <p> containing "Our Price" nearby ---
        for tag in soup.find_all(["span", "p", "div"]):
            text = tag.get_text(strip=True)
            if "Our Price" in text or "our price" in text.lower():
                match = re.search(r'\$[\d,]+', text)
                if match:
                    return match.group(0)

    except Exception as e:
        print(f"  [List Price Error] {e}")
    return ""

# ✅ NEW: Extract Dimensions text from product-specs-modal → DIMENSIONS section
# The modal content is already embedded in the page HTML (hidden), no click needed.
# Output format: "Clearance4.375'Maximum overall height32.750Product depth18"..."
def extract_dimensions_text(soup):
    try:
        # Step 1: Find the product-specs-modal dialog/div
        modal = soup.find(id="product-specs-modal")

        # Fallback: if modal not found by id, try dialog tag or any container with that id pattern
        if not modal:
            modal = soup.find(attrs={"modal-id": "product-specs-modal"})
        if not modal:
            modal = soup  # last resort: search whole page

        # Step 2: Find specs-attributes-section with h3 "DIMENSIONS" inside modal
        sections = modal.find_all("div", class_="specs-attributes-section")
        for sec in sections:
            h3 = sec.find("h3")
            if h3 and "DIMENSIONS" in h3.get_text(strip=True).upper():
                # Step 3: Extract all span pairs and concatenate
                spans = sec.find_all("span")
                result = ""
                for span in spans:
                    result += span.get_text(strip=True)
                return result

        # Fallback: get simple dimension text from the accordion preview (Width / Height / Depth line)
        accordions = soup.find_all("div", class_="accordion-item")
        for accordion in accordions:
            h2 = accordion.find("h2")
            if h2 and "features" in h2.get_text(strip=True).lower() and "dimension" in h2.get_text(strip=True).lower():
                p_tag = accordion.find("p", class_="text-body")
                if p_tag:
                    return p_tag.get_text(strip=True)

    except Exception as e:
        print(f"  [Dimensions Text Error] {e}")
    return ""

# ✅ NEW: Extract Features from product-specs-modal → FEATURES section
# Output format: key\nvalue\nkey\nvalue (one per line, alternating label and value)
def extract_features_from_modal(soup):
    try:
        # Step 1: Find the product-specs-modal (embedded hidden in page HTML)
        modal = soup.find(id="product-specs-modal")
        if not modal:
            modal = soup.find(attrs={"modal-id": "product-specs-modal"})
        if not modal:
            modal = soup  # last resort: search whole page

        # Step 2: Find specs-attributes-section with h3 "FEATURES" inside modal
        sections = modal.find_all("div", class_="specs-attributes-section")
        for sec in sections:
            h3 = sec.find("h3")
            if h3 and "FEATURES" in h3.get_text(strip=True).upper():
                # Step 3: Extract all spans — odd = label, even = value
                spans = sec.find_all("span")
                lines = []
                for span in spans:
                    text = span.get_text(strip=True)
                    if text:
                        lines.append(text)
                return "\n".join(lines)

    except Exception as e:
        print(f"  [Features Modal Error] {e}")
    return ""

# ✅ NEW: Extract More Information (bullet points joined by newline)
def extract_more_information(soup):
    try:
        accordions = soup.find_all("div", class_="accordion-item")
        for accordion in accordions:
            h2 = accordion.find("h2")
            if h2 and "more information" in h2.get_text(strip=True).lower():
                ul = accordion.find("ul")
                if ul:
                    items = [li.get_text(strip=True) for li in ul.find_all("li")]
                    return "\n".join(items)
                # Fallback: get all text from content div
                content_div = accordion.find("div", class_=lambda c: c and "pb-5" in c)
                if content_div:
                    return content_div.get_text(separator="\n", strip=True)
    except Exception as e:
        print(f"  [More Information Error] {e}")
    return ""

# ✅ NEW: Extract Warranty text
def extract_warranty(soup):
    try:
        accordions = soup.find_all("div", class_="accordion-item")
        for accordion in accordions:
            h2 = accordion.find("h2")
            if h2 and "warranty" in h2.get_text(strip=True).lower():
                content_div = accordion.find("div", class_=lambda c: c and "pb-5" in c)
                if content_div:
                    return content_div.get_text(separator=" ", strip=True)
    except Exception as e:
        print(f"  [Warranty Error] {e}")
    return ""

# ✅ NEW: Extract Care Instructions text
def extract_care_instructions(soup):
    try:
        accordions = soup.find_all("div", class_="accordion-item")
        for accordion in accordions:
            h2 = accordion.find("h2")
            if h2 and "care" in h2.get_text(strip=True).lower():
                content_div = accordion.find("div", class_=lambda c: c and "pb-5" in c)
                if content_div:
                    # Check for list items first
                    ul = accordion.find("ul")
                    if ul:
                        items = [li.get_text(strip=True) for li in ul.find_all("li")]
                        return "\n".join(items)
                    return content_div.get_text(separator=" ", strip=True)
    except Exception as e:
        print(f"  [Care Instructions Error] {e}")
    return ""

# ✅ NEW: Extract Assembly Required from product-specs-modal → ASSEMBLY section
# Output: "No" or "Yes"
def extract_assembly_required(soup):
    try:
        modal = soup.find(id="product-specs-modal")
        if not modal:
            modal = soup.find(attrs={"modal-id": "product-specs-modal"})
        if not modal:
            modal = soup

        sections = modal.find_all("div", class_="specs-attributes-section")
        for sec in sections:
            h3 = sec.find("h3")
            if h3 and "ASSEMBLY" in h3.get_text(strip=True).upper():
                spans = sec.find_all("span")
                # spans come in pairs: label, value — find "Assembly required" label
                for i in range(0, len(spans) - 1, 2):
                    label = spans[i].get_text(strip=True).lower()
                    value = spans[i+1].get_text(strip=True)
                    if "assembly required" in label:
                        return value
                # Fallback: return last span value if only one pair
                if len(spans) >= 2:
                    return spans[1].get_text(strip=True)
    except Exception as e:
        print(f"  [Assembly Required Error] {e}")
    return ""

# ✅ NEW: Extract Specification Sheet URL
# Finds <a> tag with sub-section-id containing "spec_sheet_link" and returns full href URL
def extract_specification_sheet(soup, base_url="https://gabriellawhite.com"):
    try:
        div = soup.find("div", attrs={"sub-section-id": lambda v: v and "spec_sheet_link" in v})
        if div:
            a_tag = div.find("a", href=True)
            if a_tag:
                href = a_tag["href"]
                # If relative URL, prepend base domain
                if href.startswith("/"):
                    return base_url + href
                return href
    except Exception as e:
        print(f"  [Specification Sheet Error] {e}")
    return ""

# ✅ NEW: Extract Pillow Size options (all available sizes, newline separated)
# Gets all <p> labels inside name="properties[pillow_size]" radio inputs
def extract_pillow_size(soup):
    try:
        inputs = soup.find_all("input", attrs={"name": "properties[pillow_size]"})
        sizes = []
        for inp in inputs:
            label_id = inp.get("id")
            if label_id:
                label_tag = soup.find("label", attrs={"for": label_id})
                if label_tag:
                    p = label_tag.find("p")
                    if p:
                        text = p.get_text(strip=True)
                        if text and text not in sizes:
                            sizes.append(text)
        return "\n".join(sizes)
    except Exception as e:
        print(f"  [Pillow Size Error] {e}")
    return ""

# ✅ NEW: Extract Material/Fill Material options (comma separated)
# Gets all <p> labels inside name="properties[fill_material]" radio inputs
def extract_material(soup):
    try:
        inputs = soup.find_all("input", attrs={"name": "properties[fill_material]"})
        materials = []
        for inp in inputs:
            label_id = inp.get("id")
            if label_id:
                label_tag = soup.find("label", attrs={"for": label_id})
                if label_tag:
                    p = label_tag.find("p")
                    if p:
                        text = p.get_text(strip=True)
                        if text and text not in materials:
                            materials.append(text)
        return ", ".join(materials)
    except Exception as e:
        print(f"  [Material Error] {e}")
    return ""

# ------------------------------
# MAIN SCRAPING LOOP
# ------------------------------
batch_counter = 0
batch_size = 5

for idx, row in df.iterrows():
    if pd.notna(df.at[idx, "SKU"]) and str(df.at[idx, "SKU"]).strip() != "":
        print(f"Skipping {idx+1}: Already scraped.")
        continue

    url = row["Source"]
    print(f"\nScraping {idx+1}/{len(df)} → {row['Product Name']}")

    try:
        # Add retry mechanism to handle network issues
        retries = 3
        while retries > 0:
            try:
                response = requests.get(url, headers=headers, timeout=20)
                if response.status_code == 200:
                    break
                else:
                    print(f"Error fetching {url}: Status Code {response.status_code}")
                    retries -= 1
                    time.sleep(3)
            except requests.RequestException as e:
                print(f"Error fetching {url}: {e}")
                retries -= 1
                time.sleep(3)

        if retries == 0:
            print(f"Failed to fetch {url} after multiple attempts.")
            continue

        soup = BeautifulSoup(response.text, "html.parser")

        # ------------------------------
        # SKU
        # ------------------------------
        sku_tag = soup.find("p", id=lambda x: x and x.startswith("Sku-template"))
        if sku_tag:
            sku = sku_tag.get_text(strip=True).replace("SKU:", "").strip()
            df.at[idx, "SKU"] = sku
            df.at[idx, "Product Family Id"] = row["Product Family Id"]

        # ------------------------------
        # DESCRIPTION
        # ------------------------------
        desc_div = soup.find("div", class_="inline-richtext")
        if desc_div:
            df.at[idx, "Description"] = desc_div.get_text(separator=" ", strip=True)

        # ------------------------------
        # DIMENSIONS & FEATURES
        # ------------------------------
        sections = soup.find_all("div", class_="specs-attributes-section")

        dimensions_map = {
            "Product weight": "Weight",
            "Product width": "Width",
            "Product depth": "Depth",
            "Product diameter": "Diameter",
            "Product length": "Length",
            "Product height": "Height",
            "Seat depth": "Seat Depth",
            "Seat height": "Seat Height",
            "Seat width": "Seat Width",
            "Seat cushion depth": "Cushion",
            "Seat cushion height": "Cushion",
            "Seat cushion width": "Cushion",
            "Seat height with cushion": "Cushion",
            "Seat height without cushion": "Cushion",
            "Shade diffuser depth at bottom": "Shade Details",
            "Shade diffuser depth at top": "Shade Details",
            "Shade diffuser width at bottom": "Shade Details",
            "Shade diffuser width at top": "Shade Details",
            "Base width": "Base",
            "Base diameter": "Base",
            "Base depth": "Base",
            "Canopy diameter": "Canopy",
            "Canopy height": "Canopy",
            "Canopy width": "Canopy"
        }

        features_map = {
            "Finish family": "Finish",
            "Com fabric railroad yardage": "Com",
            "Com fabric up the roll yardage": "Com",
            "Color family": "Color",
            "Pattern": "Pattern"
        }

        temp_dimensions = {col: [] for col in dimension_cols}
        temp_features = {col: [] for col in feature_cols}

        for sec in sections:
            h3 = sec.find("h3")
            if not h3:
                continue

            title = h3.get_text(strip=True).upper()

            spans = sec.find_all("span")
            pairs = [
                (spans[i].get_text(strip=True),
                 spans[i+1].get_text(strip=True) if i+1 < len(spans) else "")
                for i in range(0, len(spans), 2)
            ]

            if "DIMENSIONS" in title:
                for k, v in pairs:
                    if k in dimensions_map:
                        col_name = dimensions_map[k]
                        temp_dimensions[col_name].append(clean_dimension(v))

            elif "FEATURES" in title:
                for k, v in pairs:
                    if k in features_map:
                        col_name = features_map[k]
                        temp_features[col_name].append(v)

        for col, vals in temp_dimensions.items():
            df.at[idx, col] = ", ".join(vals)

        for col, vals in temp_features.items():
            df.at[idx, col] = ", ".join(vals)

        # ✅ NEW COLUMNS — scrape & assign
        df.at[idx, "Price"]               = extract_list_price(soup)
        df.at[idx, "Dimensions"]          = extract_dimensions_text(soup)
        df.at[idx, "Features"]            = extract_features_from_modal(soup)
        df.at[idx, "More Information"]    = extract_more_information(soup)
        df.at[idx, "Warranty"]            = extract_warranty(soup)
        df.at[idx, "Care Instructions"]   = extract_care_instructions(soup)
        df.at[idx, "Assembly Required"]   = extract_assembly_required(soup)
        df.at[idx, "Specification Sheet"] = extract_specification_sheet(soup)
        df.at[idx, "Pillow Size"]         = extract_pillow_size(soup)
        df.at[idx, "Material"]            = extract_material(soup)

        print(f"  SKU={df.at[idx,'SKU']} | Price={df.at[idx,'Price']} | Dims={df.at[idx,'Dimensions'][:40]}...")

        # ------------------------------
        # BATCH SAVE
        # ------------------------------
        batch_counter += 1
        if batch_counter >= batch_size:
            df.to_excel(output_file, index=False)
            print("✔ Autosaved batch")
            batch_counter = 0

        time.sleep(1)

    except Exception as e:
        print(f"Error scraping {url}: {e}")

# Final Save
df.to_excel(output_file, index=False)
print("\n🎉 ALL DONE — File saved at:")
print(output_file)