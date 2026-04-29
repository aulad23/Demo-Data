from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from bs4 import BeautifulSoup
import pandas as pd
import time
import re
from fractions import Fraction

# --------------------------------------------------------
# Convert Fraction / Mixed fraction to Decimal
# --------------------------------------------------------
def convert_fraction_to_decimal(value):
    if not value:
        return ""
    try:
        value = value.replace('"', '').strip()

        if value in ("–", "-", "—", ""):
            return ""

        if re.match(r'^\d+[-\s]\d+/\d+$', value):
            whole, frac = re.split(r'[-\s]', value, maxsplit=1)
            return str(float(whole) + float(Fraction(frac)))

        if re.match(r'^\d+/\d+$', value):
            return str(float(Fraction(value)))

        if re.match(r'^\d+(\.\d+)?$', value):
            return value

    except:
        pass

    return ""

# --------------------------------------------------------
# Selenium Setup
# --------------------------------------------------------
chrome_options = Options()
# chrome_options.add_argument("--headless")
chrome_options.add_argument("--no-sandbox")
chrome_options.add_argument("--disable-dev-shm-usage")

driver = webdriver.Chrome(options=chrome_options)
driver.set_page_load_timeout(60)
wait = WebDriverWait(driver, 30)

# --------------------------------------------------------
# Input / Output Files
# --------------------------------------------------------
input_path = "alfonsomarina_Boxes.xlsx"
df_input = pd.read_excel(input_path)

final_path = "alfonsomarina_Boxes_final.xlsx"

# ✅ Updated column order: Manufacturer first, Product URL → Source, Image URL from page
columns = [
    "Manufacturer", "Source", "Image URL", "Product Name", "SKU",
    "Product Family Id", "Description", "Weight", "Width",
    "Depth", "Diameter", "Height", "Finish",
    "Dimensions CM", "Dimensions IN", "Character", "Lead Time",
    "As Shown", "Tearsheet Link", "Materials", "Notes"
]
pd.DataFrame(columns=columns).to_excel(final_path, index=False)

# --------------------------------------------------------
# Normalize column names
# --------------------------------------------------------
df_input.columns = [c.strip().replace(" ", "_").lower() for c in df_input.columns]

# --------------------------------------------------------
# Start Scraping
# --------------------------------------------------------
total = len(df_input)
print(f"🟢 Starting scraping for {total} products...\n")

all_rows = []

for idx, row in df_input.iterrows():
    # ✅ Read from "source" column (previously "product_url")
    product_url = row.get("source", row.get("product_url", ""))
    product_name = str(row.get("product_name", "")).strip()

    if not product_url:
        print(f"[{idx + 1}/{total}] Skipping row, Source URL missing")
        continue

    product_name = product_name.capitalize()
    product_family_id = re.split(r'[-,._]', product_name, maxsplit=1)[0].strip()

    try:
        driver.get(product_url)
        wait.until(EC.presence_of_element_located((By.CLASS_NAME, "elementor-widget-container")))
        time.sleep(1)
        soup = BeautifulSoup(driver.page_source, "html.parser")
    except Exception as e:
        print(f"⚠️ Failed to load {product_url}: {e}")
        continue

    # ✅ Image URL — scrape from details page (wp-post-image)
    image_url = ""
    img_tag = soup.find("img", class_="wp-post-image")
    if img_tag:
        # Prefer data-large_image, fallback to src
        image_url = (
            img_tag.get("data-large_image")
            or img_tag.get("data-src")
            or img_tag.get("src")
            or ""
        )

    # -------------------------------
    # SKU
    # -------------------------------
    sku_tag = soup.find(string=re.compile("PRODUCT CODE"))
    sku = sku_tag.split(":")[-1].strip() if sku_tag else ""

    # -------------------------------
    # Dimensions CM, IN + Width/Depth/Height/Diameter
    # + Character, Lead Time, As Shown
    # -------------------------------
    Weight = Width = Depth = Height = Diameter = ""
    Dimensions_CM = ""
    Dimensions_IN = ""
    Character = ""
    Lead_Time = ""
    As_Shown = ""

    dim_tags = soup.find_all("div", class_="elementor-widget-container")

    cm_section = False
    in_section = False
    cm_parts = []
    in_parts = []

    for tag in dim_tags:
        text = tag.get_text(strip=True)

        if "DIMENSIONS CM" in text:
            cm_section = True
            in_section = False
            continue

        if "DIMENSIONS IN" in text:
            in_section = True
            cm_section = False
            continue

        if text.startswith("Character"):
            cm_section = False
            in_section = False
            Character = text.split(":", 1)[-1].strip() if ":" in text else ""
            continue

        if text.startswith("Lead Time"):
            Lead_Time = text.split(":", 1)[-1].strip() if ":" in text else ""
            continue

        if text.startswith("As Shown"):
            As_Shown = text.split(":", 1)[-1].strip() if ":" in text else ""
            continue

        if cm_section:
            if text.startswith(("W:", "D:", "H:", "Dia")):
                cm_parts.append(text)

        if in_section:
            if text.startswith("W:"):
                raw = text.replace("W:", "").strip()
                in_parts.append(text)
                Width = convert_fraction_to_decimal(raw)
            elif text.startswith("D:"):
                raw = text.replace("D:", "").strip()
                in_parts.append(text)
                Depth = convert_fraction_to_decimal(raw)
            elif text.startswith("H:"):
                raw = text.replace("H:", "").strip()
                in_parts.append(text)
                Height = convert_fraction_to_decimal(raw)
            elif text.startswith("Dia") or text.startswith("Diameter"):
                raw = re.sub(r'^Dia(?:meter)?:\s*', '', text).strip()
                in_parts.append(text)
                Diameter = convert_fraction_to_decimal(raw)

        if text.lower().startswith("weight:"):
            Weight = convert_fraction_to_decimal(text.replace("Weight:", "").strip())

    Dimensions_CM = " | ".join(cm_parts) if cm_parts else ""
    Dimensions_IN = " | ".join(in_parts) if in_parts else ""

    # -------------------------------
    # Tearsheet Link
    # -------------------------------
    Tearsheet_Link = ""
    tear_tag = soup.find("a", string=re.compile("TEAR SHEET", re.I))
    if not tear_tag:
        tear_span = soup.find("span", string=re.compile("TEAR SHEET", re.I))
        if tear_span:
            tear_tag = tear_span.find_parent("a")
    if tear_tag and tear_tag.get("href"):
        Tearsheet_Link = tear_tag["href"]

    # -------------------------------
    # Description, Materials, Notes
    # -------------------------------
    description = ""
    Materials = ""
    Notes = ""

    desc_header = soup.find(
        "h2",
        class_="elementor-heading-title elementor-size-default",
        string=re.compile("DETAILS", re.I)
    )

    if desc_header:
        next_section = desc_header.find_next("section")
        if next_section:
            desc_header.decompose()

            for tag in next_section.find_all("div", class_="elementor-widget-container"):
                tag_text = tag.get_text(strip=True)
                if tag_text.upper().startswith("MATERIALS"):
                    Materials = tag_text.split(":", 1)[-1].strip() if ":" in tag_text else ""
                elif tag_text.upper().startswith("NOTES"):
                    notes_raw = tag.get_text(separator="\n", strip=True)
                    Notes = notes_raw.split(":", 1)[-1].strip() if ":" in notes_raw else notes_raw

            for unwanted in next_section.find_all(["a", "button", "script", "style"]):
                unwanted.decompose()
            description = next_section.get_text(separator="\n", strip=True)

    # -------------------------------
    # Finish
    # -------------------------------
    Finish = ""
    finish_links = soup.find_all("a", class_="jet-listing-dynamic-terms__link")
    if finish_links:
        finish_names = []
        for link in finish_links:
            name = link.get_text(strip=True)
            if name:
                parts = name.split(" ", 1)
                if len(parts) == 2 and parts[0].isdigit():
                    name = parts[0] + " " + parts[1].title()
                else:
                    name = name.title()
                finish_names.append(name)
        Finish = ", ".join(finish_names)

    # -------------------------------
    # ✅ Append row with Manufacturer + Source
    # -------------------------------
    all_rows.append({
        "Manufacturer": "Alfonso Marina",        # ✅ Fixed vendor name
        "Source": product_url,                   # ✅ Renamed from Product URL
        "Image URL": image_url,                  # ✅ Scraped from details page
        "Product Name": product_name,
        "SKU": sku,
        "Product Family Id": product_family_id,
        "Description": description,
        "Weight": Weight,
        "Width": Width,
        "Depth": Depth,
        "Diameter": Diameter,
        "Height": Height,
        "Finish": Finish,
        "Dimensions CM": Dimensions_CM,
        "Dimensions IN": Dimensions_IN,
        "Character": Character,
        "Lead Time": Lead_Time,
        "As Shown": As_Shown,
        "Tearsheet Link": Tearsheet_Link,
        "Materials": Materials,
        "Notes": Notes
    })

    print(f"[{idx + 1}/{total}] ✅ {product_name} | SKU: {sku} | Image: {image_url[:60]}...")

# --------------------------------------------------------
# Save final Excel
# --------------------------------------------------------
pd.DataFrame(all_rows, columns=columns).to_excel(final_path, index=False)
driver.quit()
print(f"\n✅ Done! Saved: {final_path}")